"""
app.py - the graphical user interface (GUI) of Smart PDF Converter.

Run it with:   python app.py

Important idea: conversion can take many seconds. If we did it directly inside
a button click, the window would freeze ("Not responding"). So:

    * the GUI (main thread) draws the window and handles clicks;
    * a background WORKER THREAD converts the files one by one;
    * the worker sends progress messages through a thread-safe queue;
    * the GUI checks that queue every 100 ms and updates the screen.

Rule: only the main thread may touch GUI widgets. The worker only puts
messages in the queue.
"""

from __future__ import annotations

import os
import queue
import sys
import threading
from pathlib import Path
from tkinter import filedialog, messagebox

try:
    import customtkinter as ctk
except ImportError:
    # Show a friendly message instead of a scary traceback.
    import tkinter
    root = tkinter.Tk()
    root.withdraw()
    messagebox.showerror(
        "Missing library",
        "The 'customtkinter' library is not installed.\n\n"
        "Open Command Prompt and run:\n    pip install customtkinter",
    )
    sys.exit(1)

from converters import SUPPORTED_EXTENSIONS, ConversionResult, convert_file

# Colours used for status text: (light mode, dark mode)
COLOR_OK = ("#1a8f3c", "#4cd37b")
COLOR_FAIL = ("#c0392b", "#ff6b5e")
COLOR_BUSY = ("#b9770e", "#f5b041")
COLOR_MUTED = ("gray40", "gray65")


def default_output_dir() -> Path:
    return Path.home() / "Documents" / "Smart PDF Converter"


class SmartPdfConverterApp(ctk.CTk):
    """The main window."""

    def __init__(self) -> None:
        super().__init__()
        self.title("Smart PDF Converter")
        self.geometry("960x740")
        self.minsize(820, 660)

        self.files: list[Path] = []                 # files waiting to be converted
        self.rows: dict[Path, dict] = {}            # widgets for each file row
        self.events: queue.Queue = queue.Queue()    # worker -> GUI messages
        self.is_running = False
        self.output_var = ctk.StringVar(value=str(default_output_dir()))

        self._build_ui()

    # ------------------------------------------------------------------
    # Building the interface
    # ------------------------------------------------------------------
    def _build_ui(self) -> None:
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=3)   # file list grows
        self.grid_rowconfigure(5, weight=2)   # results log grows

        # --- Header ---
        header = ctk.CTkFrame(self, fg_color="transparent")
        header.grid(row=0, column=0, sticky="ew", padx=24, pady=(20, 8))
        ctk.CTkLabel(header, text="Smart PDF Converter",
                     font=ctk.CTkFont(size=28, weight="bold")).pack(anchor="w")
        ctk.CTkLabel(
            header,
            text="Word, PowerPoint, Excel, images and text files  ->  PDF",
            text_color=COLOR_MUTED,
        ).pack(anchor="w")

        # --- File list card ---
        card = ctk.CTkFrame(self, corner_radius=14)
        card.grid(row=1, column=0, sticky="nsew", padx=24, pady=8)
        card.grid_columnconfigure(0, weight=1)
        card.grid_rowconfigure(1, weight=1)

        bar = ctk.CTkFrame(card, fg_color="transparent")
        bar.grid(row=0, column=0, sticky="ew", padx=14, pady=(14, 6))
        self.add_button = ctk.CTkButton(bar, text="+  Add Files", width=130, command=self._add_files)
        self.add_button.pack(side="left")
        self.clear_button = ctk.CTkButton(
            bar, text="Clear List", width=110, fg_color="transparent",
            border_width=1, text_color=("gray10", "gray90"), command=self._clear_files)
        self.clear_button.pack(side="left", padx=10)
        self.count_label = ctk.CTkLabel(bar, text="0 files", text_color=COLOR_MUTED)
        self.count_label.pack(side="right")

        self.list_frame = ctk.CTkScrollableFrame(card, fg_color="transparent")
        self.list_frame.grid(row=1, column=0, sticky="nsew", padx=8, pady=(0, 10))
        self.list_frame.grid_columnconfigure(0, weight=1)
        self.empty_label = ctk.CTkLabel(
            self.list_frame,
            text="No files yet.\nClick \"Add Files\" to choose documents, images or text files.",
            text_color=COLOR_MUTED)
        self.empty_label.pack(pady=50)

        # --- Output folder ---
        out = ctk.CTkFrame(self, corner_radius=14)
        out.grid(row=2, column=0, sticky="ew", padx=24, pady=8)
        out.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(out, text="Save PDFs to:").grid(row=0, column=0, padx=(14, 8), pady=14)
        self.output_entry = ctk.CTkEntry(out, textvariable=self.output_var)
        self.output_entry.grid(row=0, column=1, sticky="ew", pady=14)
        self.browse_button = ctk.CTkButton(out, text="Browse...", width=100, command=self._choose_output)
        self.browse_button.grid(row=0, column=2, padx=8, pady=14)
        self.open_button = ctk.CTkButton(out, text="Open Output Folder", width=160,
                                         command=self._open_output_folder)
        self.open_button.grid(row=0, column=3, padx=(0, 14), pady=14)

        # --- Convert button + progress ---
        action = ctk.CTkFrame(self, fg_color="transparent")
        action.grid(row=3, column=0, sticky="ew", padx=24, pady=(8, 0))
        action.grid_columnconfigure(0, weight=1)
        self.convert_button = ctk.CTkButton(
            action, text="Convert to PDF", height=46,
            font=ctk.CTkFont(size=16, weight="bold"), command=self._start_conversion)
        self.convert_button.grid(row=0, column=0, sticky="ew")

        self.progress = ctk.CTkProgressBar(action, height=14)
        self.progress.set(0)
        self.progress.grid(row=1, column=0, sticky="ew", pady=(12, 2))
        self.progress_label = ctk.CTkLabel(action, text="Ready", text_color=COLOR_MUTED)
        self.progress_label.grid(row=2, column=0, sticky="w")

        # --- Results log ---
        ctk.CTkLabel(self, text="Results", font=ctk.CTkFont(size=14, weight="bold")
                     ).grid(row=4, column=0, sticky="w", padx=26, pady=(6, 0))
        self.log = ctk.CTkTextbox(self, wrap="word", state="disabled")
        self.log.grid(row=5, column=0, sticky="nsew", padx=24, pady=(4, 20))
        self.log.tag_config("ok", foreground="#2ecc71")
        self.log.tag_config("fail", foreground="#e74c3c")
        self.log.tag_config("info", foreground="#7f8c8d")

    # ------------------------------------------------------------------
    # File list handling
    # ------------------------------------------------------------------
    def _add_files(self) -> None:
        patterns = " ".join(f"*{ext}" for ext in SUPPORTED_EXTENSIONS)
        chosen = filedialog.askopenfilenames(
            title="Select files to convert",
            filetypes=[("Supported files", patterns),
                       ("Word", "*.docx"), ("PowerPoint", "*.pptx"), ("Excel", "*.xlsx"),
                       ("Images", "*.jpg *.jpeg *.png"), ("Text", "*.txt")],
        )
        for item in chosen:
            path = Path(item)
            if path not in self.rows:
                self.files.append(path)
                self._add_row(path)
        self._refresh_count()

    def _add_row(self, path: Path) -> None:
        self.empty_label.pack_forget()
        frame = ctk.CTkFrame(self.list_frame, fg_color=("gray88", "gray20"))
        frame.pack(fill="x", padx=4, pady=3)
        frame.grid_columnconfigure(0, weight=1)

        name = ctk.CTkLabel(frame, text=path.name, anchor="w")
        name.grid(row=0, column=0, sticky="ew", padx=12, pady=8)
        status = ctk.CTkLabel(frame, text="Pending", text_color=COLOR_MUTED, width=110, anchor="e")
        status.grid(row=0, column=1, padx=6)
        remove = ctk.CTkButton(frame, text="x", width=28, height=28, fg_color="transparent",
                               border_width=1, text_color=("gray10", "gray90"),
                               command=lambda p=path: self._remove_file(p))
        remove.grid(row=0, column=2, padx=(0, 8))
        self.rows[path] = {"frame": frame, "status": status, "remove": remove}

    def _remove_file(self, path: Path) -> None:
        if self.is_running:
            return
        self.files.remove(path)
        self.rows.pop(path)["frame"].destroy()
        self._refresh_count()

    def _clear_files(self) -> None:
        if self.is_running:
            return
        for row in self.rows.values():
            row["frame"].destroy()
        self.rows.clear()
        self.files.clear()
        self._refresh_count()

    def _refresh_count(self) -> None:
        total = len(self.files)
        self.count_label.configure(text=f"{total} file{'s' if total != 1 else ''}")
        if total == 0:
            self.empty_label.pack(pady=50)

    def _set_status(self, path: Path, text: str, color) -> None:
        row = self.rows.get(path)
        if row:
            row["status"].configure(text=text, text_color=color)

    # ------------------------------------------------------------------
    # Output folder
    # ------------------------------------------------------------------
    def _choose_output(self) -> None:
        folder = filedialog.askdirectory(title="Choose where to save the PDF files")
        if folder:
            self.output_var.set(str(Path(folder)))

    def _open_output_folder(self) -> None:
        folder = Path(self.output_var.get().strip())
        if not folder.exists():
            messagebox.showinfo("Folder not found",
                                "This folder does not exist yet. It is created when you convert files.")
            return
        try:
            os.startfile(folder)  # Windows only: opens File Explorer
        except (AttributeError, OSError) as exc:
            messagebox.showerror("Cannot open folder", str(exc))

    # ------------------------------------------------------------------
    # Conversion (GUI side)
    # ------------------------------------------------------------------
    def _set_controls_enabled(self, enabled: bool) -> None:
        state = "normal" if enabled else "disabled"
        for widget in (self.add_button, self.clear_button, self.browse_button,
                       self.convert_button, self.output_entry):
            widget.configure(state=state)
        for row in self.rows.values():
            row["remove"].configure(state=state)

    def _start_conversion(self) -> None:
        if self.is_running:
            return
        if not self.files:
            messagebox.showinfo("Nothing to convert", "Please add at least one file first.")
            return
        output_text = self.output_var.get().strip()
        if not output_text:
            messagebox.showwarning("Output folder", "Please choose an output folder.")
            return
        output_dir = Path(output_text)
        try:
            output_dir.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            messagebox.showerror("Output folder", f"Cannot use this folder:\n{exc}")
            return

        self.is_running = True
        self._set_controls_enabled(False)
        self.progress.set(0)
        self.progress_label.configure(text="Starting...")
        self._clear_log()
        for path in self.files:
            self._set_status(path, "Waiting", COLOR_MUTED)

        worker = threading.Thread(target=self._worker, args=(list(self.files), output_dir), daemon=True)
        worker.start()
        self.after(100, self._poll_events)

    def _worker(self, files: list[Path], output_dir: Path) -> None:
        """Runs in the BACKGROUND thread. Never touch widgets here!"""
        succeeded = failed = 0
        total = len(files)
        for index, path in enumerate(files, start=1):
            self.events.put(("start", path, index, total))
            result = convert_file(path, output_dir)
            if result.success:
                succeeded += 1
            else:
                failed += 1
            self.events.put(("done", result, index, total))
        self.events.put(("finished", succeeded, failed))

    def _poll_events(self) -> None:
        """Runs in the MAIN thread every 100 ms: read worker messages, update the screen."""
        try:
            while True:
                self._handle_event(self.events.get_nowait())
        except queue.Empty:
            pass
        if self.is_running:
            self.after(100, self._poll_events)

    def _handle_event(self, event: tuple) -> None:
        kind = event[0]
        if kind == "start":
            _, path, index, total = event
            self._set_status(path, "Converting...", COLOR_BUSY)
            self.progress_label.configure(text=f"Converting {index} of {total}: {path.name}")
        elif kind == "done":
            _, result, index, total = event
            self._show_result(result)
            self.progress.set(index / total)
        elif kind == "finished":
            _, succeeded, failed = event
            self.is_running = False
            self._set_controls_enabled(True)
            summary = f"Finished: {succeeded} succeeded, {failed} failed."
            self.progress_label.configure(text=summary)
            self._log(f"\n{summary}\n", "info")

    def _show_result(self, result: ConversionResult) -> None:
        if result.success:
            self._set_status(result.source, "Done", COLOR_OK)
            self._log(f"[OK]    {result.source.name}  ->  {result.output}\n", "ok")
        else:
            self._set_status(result.source, "Failed", COLOR_FAIL)
            self._log(f"[FAIL]  {result.source.name}\n        Reason: {result.message}\n", "fail")

    # ------------------------------------------------------------------
    # Log box helpers
    # ------------------------------------------------------------------
    def _log(self, text: str, tag: str) -> None:
        self.log.configure(state="normal")
        self.log.insert("end", text, tag)
        self.log.see("end")
        self.log.configure(state="disabled")

    def _clear_log(self) -> None:
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")


def main() -> None:
    ctk.set_appearance_mode("system")        # follows Windows light/dark mode
    ctk.set_default_color_theme("blue")
    SmartPdfConverterApp().mainloop()


if __name__ == "__main__":
    main()
