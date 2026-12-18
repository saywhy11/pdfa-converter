from __future__ import annotations

import tempfile
import threading
import traceback
from pathlib import Path
from tkinter import filedialog, messagebox

import customtkinter as ctk

import core


APP_TITLE = "PDF/A-2b / 3b Converter + veraPDF Validator"


class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("900x660")
        self.minsize(800, 580)

        # Fonts
        self.ui_font = ctk.CTkFont(family="Segoe UI", size=13)
        self.ui_font_bold = ctk.CTkFont(family="Segoe UI", size=13, weight="bold")
        self.log_font = ctk.CTkFont(family="Consolas", size=11)

        self.files: list[Path] = []
        self.output_dir: Path | None = None
        self._running = False

        self._build_ui()
        self._apply_log_tags()

    # ---------------- UI ----------------
    def _build_ui(self):
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(3, weight=1)

        # --- Row 0: toolbar ---
        top = ctk.CTkFrame(self)
        top.grid(row=0, column=0, sticky="ew", padx=12, pady=(12, 6))
        top.grid_columnconfigure(4, weight=1)

        ctk.CTkButton(
            top, text="Add Files…", width=110, font=self.ui_font, command=self.add_files
        ).grid(row=0, column=0, padx=(8, 4), pady=8)

        ctk.CTkButton(
            top, text="Clear", width=70, font=self.ui_font, command=self.clear_files
        ).grid(row=0, column=1, padx=4, pady=8)

        self.part2_var = ctk.BooleanVar(value=True)
        self.part3_var = ctk.BooleanVar(value=False)

        self.chk_2b = ctk.CTkCheckBox(
            top,
            text="PDF/A-2b",
            font=self.ui_font,
            variable=self.part2_var,
            onvalue=True,
            offvalue=False,
            command=self._update_idle_status,
        )
        self.chk_2b.grid(row=0, column=2, padx=(18, 4), pady=8)

        self.chk_3b = ctk.CTkCheckBox(
            top,
            text="PDF/A-3b",
            font=self.ui_font,
            variable=self.part3_var,
            onvalue=True,
            offvalue=False,
            command=self._update_idle_status,
        )
        self.chk_3b.grid(row=0, column=3, padx=4, pady=8)

        out_frame = ctk.CTkFrame(top, fg_color="transparent")
        out_frame.grid(row=0, column=4, sticky="e", padx=8, pady=8)

        self.out_label = ctk.CTkLabel(
            out_frame, text="Output: same as source", font=self.ui_font
        )
        self.out_label.pack(side="left", padx=(0, 6))

        ctk.CTkButton(
            out_frame, text="Choose…", width=80, font=self.ui_font, command=self.choose_output_dir
        ).pack(side="left")

        ctk.CTkButton(
            out_frame, text="Reset", width=60, font=self.ui_font, command=self.reset_output_dir
        ).pack(side="left", padx=(4, 0))

        # --- Row 1: file list ---
        file_frame = ctk.CTkFrame(self)
        file_frame.grid(row=1, column=0, sticky="ew", padx=12, pady=6)
        file_frame.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            file_frame, text="Selected files:", font=self.ui_font_bold
        ).grid(row=0, column=0, sticky="w", padx=8, pady=(6, 0))

        self.file_box = ctk.CTkTextbox(
            file_frame, height=110, font=self.log_font
        )
        self.file_box.grid(row=1, column=0, sticky="ew", padx=8, pady=(2, 8))
        self._refresh_file_box()

        # --- Row 2: run row ---
        run_row = ctk.CTkFrame(self)
        run_row.grid(row=2, column=0, sticky="ew", padx=12, pady=6)
        run_row.grid_columnconfigure(1, weight=1)

        self.run_btn = ctk.CTkButton(
            run_row,
            text="Convert & Verify",
            width=160,
            font=self.ui_font_bold,
            command=self.start,
        )
        self.run_btn.grid(row=0, column=0, padx=8, pady=8)

        self.progress = ctk.CTkProgressBar(run_row)
        self.progress.grid(row=0, column=1, sticky="ew", padx=8, pady=8)
        self.progress.set(0)

        self.status_lbl = ctk.CTkLabel(
            run_row, text="Ready", font=self.ui_font, anchor="e", width=240
        )
        self.status_lbl.grid(row=0, column=2, padx=(4, 8), pady=8, sticky="e")

        # --- Row 3: log ---
        log_frame = ctk.CTkFrame(self)
        log_frame.grid(row=3, column=0, sticky="nsew", padx=12, pady=(6, 12))
        log_frame.grid_columnconfigure(0, weight=1)
        log_frame.grid_rowconfigure(0, weight=1)

        self.log_box = ctk.CTkTextbox(
            log_frame, state="disabled", wrap="word", font=self.log_font
        )
        self.log_box.grid(row=0, column=0, sticky="nsew", padx=8, pady=8)

        self._update_idle_status()

    # ---------------- Log colors ----------------
    def _apply_log_tags(self):
        light = ctk.get_appearance_mode() == "Light"

        palette = {
            "header":    ("#1D4ED8", True) if light else ("#60A5FA", True),
            "subheader": ("#0369A1", False) if light else ("#38BDF8", False),
            "pass":      ("#15803D", True) if light else ("#4ADE80", True),
            "fail":      ("#B91C1C", True) if light else ("#F87171", True),
            "warn":      ("#B45309", False) if light else ("#FBBF24", False),
            "dim":       ("#6B7280", False) if light else ("#9CA3AF", False),
            "info":      ("#111827", False) if light else ("#E5E7EB", False),
        }

        base_family = "Consolas"
        # Use the underlying tkinter.Text widget so `font` is allowed
        text_widget = self.log_box._textbox
        for tag, (color, bold) in palette.items():
            font = (base_family, 11, "bold") if bold else (base_family, 11)
            text_widget.tag_config(tag, foreground=color, font=font)

    # ---------------- file selection ----------------
    def _refresh_file_box(self):
        self.file_box.configure(state="normal")
        self.file_box.delete("1.0", "end")
        if not self.files:
            self.file_box.insert("end", "No files selected.\n")
        else:
            for f in self.files:
                self.file_box.insert("end", f"{f}\n")
        self.file_box.configure(state="disabled")

    def add_files(self):
        if self._running:
            return
        paths = filedialog.askopenfilenames(
            title="Select PDF or Word files",
            filetypes=[
                ("Documents", "*.pdf *.doc *.docx"),
                ("PDF", "*.pdf"),
                ("Word", "*.doc *.docx"),
                ("All files", "*.*"),
            ],
        )
        if not paths:
            return
        seen = {str(p) for p in self.files}
        for p in paths:
            if str(p) not in seen:
                self.files.append(Path(p))
                seen.add(str(p))
        self._refresh_file_box()
        self._update_idle_status()

    def clear_files(self):
        if self._running:
            return
        self.files.clear()
        self._refresh_file_box()
        self._update_idle_status()

    def choose_output_dir(self):
        if self._running:
            return
        d = filedialog.askdirectory(title="Choose output folder")
        if d:
            self.output_dir = Path(d)
            self.out_label.configure(text=f"Output: {self.output_dir}")

    def reset_output_dir(self):
        if self._running:
            return
        self.output_dir = None
        self.out_label.configure(text="Output: same as source")

    def _selected_parts(self) -> list[int]:
        parts = []
        if self.part2_var.get():
            parts.append(2)
        if self.part3_var.get():
            parts.append(3)
        return parts

    def _update_idle_status(self):
        if self._running:
            return
        n = len(self.files)
        k = len(self._selected_parts())
        if n == 0:
            self.status_lbl.configure(text="Ready")
        elif k == 0:
            self.status_lbl.configure(text=f"{n} file(s) — tick 2b and/or 3b")
        else:
            self.status_lbl.configure(text=f"{n} file(s) × {k} format(s) = {n * k} task(s)")

    # ---------------- logging (thread-safe) ----------------
    def log(self, msg: str):
        self.after(0, self._append_log, msg)

    @staticmethod
    def _format_and_classify(raw_msg: str) -> tuple[str, str]:
        """Replace raw emojis with clean text badges and return (text, tag)."""
        text = raw_msg

        # Emoji -> ASCII badge replacements
        text = text.replace("🔄 ", "[CONVERT] ")
        text = text.replace("🔍 ", "[VERIFY]  ")
        text = text.replace("✅ ", "[PASS]    ")
        text = text.replace("❌ ", "[FAIL]    ")
        text = text.replace("⚠️ ", "[WARN]    ")
        text = text.replace("📄 ", "[WORD]    ")
        text = text.replace("🧹 ", "[CLEAN]   ")

        # Strip any remaining variation/emoji characters
        for ch in ("✅", "❌", "🔄", "🔍", "⚠️", "📄", "🧹"):
            text = text.replace(ch, "")

        # Remove common remaining emoji from core.py (e.g. ⚠️ without space)
        if "⚠️" in text:
            text = text.replace("⚠️", "[WARN]")

        # Classify line
        stripped = text.strip()
        if stripped.startswith("==="):
            return text, "header"
        if stripped.startswith("---"):
            return text, "subheader"
        if "[PASS]" in text or "is compliant" in text:
            return text, "pass"
        if "[FAIL]" in text or "FAIL:" in text or "Error:" in text or "Failed" in text:
            return text, "fail"
        if "[WARN]" in text:
            return text, "warn"
        if stripped.startswith("fynepdf-pdfa:") or stripped.startswith("fynepdf-pdfa output:"):
            return text, "dim"
        if "[CONVERT]" in text or "[VERIFY]" in text or "[WORD]" in text or "[CLEAN]" in text:
            return text, "subheader"
        return text, "info"

    def _append_log(self, msg: str):
        line, tag = self._format_and_classify(msg)
        self.log_box.configure(state="normal")
        self.log_box.insert("end", line + "\n", tag)
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    # ---------------- run ----------------
    def start(self):
        if self._running:
            return
        if not self.files:
            messagebox.showwarning("No files", "Please add at least one PDF or Word file.")
            return

        parts = self._selected_parts()
        if not parts:
            messagebox.showwarning(
                "No format selected",
                "Please tick at least one of PDF/A-2b or PDF/A-3b.",
            )
            return

        self._running = True
        self.run_btn.configure(state="disabled")
        self.chk_2b.configure(state="disabled")
        self.chk_3b.configure(state="disabled")
        self.progress.set(0)
        self.status_lbl.configure(text="Working…")

        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.configure(state="disabled")

        threading.Thread(
            target=self._worker, args=(list(self.files), parts), daemon=True
        ).start()

    def _worker(self, files: list[Path], parts: list[int]):
        total_tasks = len(files) * len(parts)
        done = 0
        passed = 0
        failed = 0

        try:
            with tempfile.TemporaryDirectory(prefix="pdfa_tmp_") as tmp:
                tmp_dir = Path(tmp)

                for src_idx, src in enumerate(files, start=1):
                    base_dir = self.output_dir or src.parent
                    base_dir.mkdir(parents=True, exist_ok=True)
                    is_word = src.suffix.lower() in (".doc", ".docx")

                    self.log("")
                    self.log(f"=== [{src_idx}/{len(files)}] {src.name} ===")

                    try:
                        pdf_input = core.ensure_pdf(
                            src,
                            tmp_dir if is_word else base_dir,
                            log=self.log,
                        )
                    except Exception as e:
                        failed += len(parts)
                        done += len(parts)
                        self.log(f"❌ Failed to prepare PDF: {e}")
                        self.log(traceback.format_exc(limit=3))
                        self._set_progress_async(done / max(total_tasks, 1))
                        continue

                    for part in parts:
                        out_path = base_dir / f"{src.stem}_PDFA-{part}b.pdf"
                        self.log(f"--- {src.name} -> PDF/A-{part}b ---")
                        self._set_status_async(
                            f"Processing {done + 1}/{total_tasks} (PDF/A-{part}b) …"
                        )
                        try:
                            result = core.convert_and_verify(
                                pdf_input, out_path, part=part, log=self.log
                            )
                            if result.get("compliant"):
                                passed += 1
                            else:
                                failed += 1
                        except Exception as e:
                            failed += 1
                            self.log(f"❌ Error: {e}")
                            self.log(traceback.format_exc(limit=3))

                        done += 1
                        self._set_progress_async(done / max(total_tasks, 1))

            self.log("")
            self.log("=" * 52)
            self.log(f"Done.  Passed: {passed}/{total_tasks}   Failed: {failed}")
            self.log("=" * 52)

        finally:
            self.after(0, self._finish, passed, failed, total_tasks)

    def _finish(self, passed: int, failed: int, total: int):
        self._running = False
        self.run_btn.configure(state="normal")
        self.chk_2b.configure(state="normal")
        self.chk_3b.configure(state="normal")
        self.progress.set(1)
        self.status_lbl.configure(text=f"Finished: {passed}/{total} passed")
        if total == 0:
            return
        if failed == 0:
            messagebox.showinfo("Done", f"All {total} task(s) passed veraPDF.")
        else:
            messagebox.showwarning(
                "Done with errors",
                f"{failed} of {total} task(s) failed or had errors.\nSee the log for details.",
            )

    def _set_status_async(self, text: str):
        self.after(0, lambda: self.status_lbl.configure(text=text))

    def _set_progress_async(self, val: float):
        self.after(0, lambda: self.progress.set(val))


if __name__ == "__main__":
    ctk.set_appearance_mode("System")
    ctk.set_default_color_theme("blue")
    App().mainloop()