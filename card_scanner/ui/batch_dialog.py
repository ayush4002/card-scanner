"""
Batch processing dialog for Card Scanner.
Pairs multi-sided cards and scans an entire folder into Excel.
"""

import os
import re
import queue
import threading
import datetime
from pathlib import Path
import tkinter as tk
from tkinter import messagebox
import customtkinter as ctk

from ..config import SUPPORTED_IMAGE_EXTENSIONS
from ..ocr_engine import OCREngine
from ..parser import CardParser
from ..excel_manager import ExcelManager

class BatchDialog(ctk.CTkToplevel):
    """Modal dialog for batch processing a directory of business cards."""

    def __init__(self, parent, target_folder: str, on_complete_callback=None):
        super().__init__(parent)
        self.parent = parent
        self.target_folder = target_folder
        self.on_complete_callback = on_complete_callback

        self.title("Batch Card Processing")
        self.geometry("680x520")
        self.minsize(580, 420)
        self.transient(parent)
        self.grab_set()

        self.is_running = True
        self.saved_count = 0

        # Scan folder for images
        self.all_files = [
            f for f in os.listdir(target_folder)
            if f.lower().endswith(SUPPORTED_IMAGE_EXTENSIONS)
        ]
        self.card_pairs = self._group_images(target_folder, self.all_files)

        self._build_ui()
        self._start_thread()

    def _build_ui(self):
        # Header
        top_frame = ctk.CTkFrame(self, fg_color="transparent")
        top_frame.pack(fill=tk.X, padx=20, pady=(20, 10))

        title_lbl = ctk.CTkLabel(
            top_frame,
            text=f"Batch Processing ({len(self.card_pairs)} Cards Found)",
            font=ctk.CTkFont(family="Segoe UI", size=18, weight="bold")
        )
        title_lbl.pack(anchor="w")

        folder_lbl = ctk.CTkLabel(
            top_frame,
            text=f"Source: {self.target_folder}",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color="gray"
        )
        folder_lbl.pack(anchor="w", pady=(2, 0))

        # Progress bar
        self.progress_bar = ctk.CTkProgressBar(self)
        self.progress_bar.pack(fill=tk.X, padx=20, pady=10)
        self.progress_bar.set(0.0)

        # Status text
        self.status_lbl = ctk.CTkLabel(
            self,
            text="Initializing OCR engine...",
            font=ctk.CTkFont(family="Segoe UI", size=12)
        )
        self.status_lbl.pack(anchor="w", padx=20, pady=(0, 6))

        # Log textbox
        self.log_box = ctk.CTkTextbox(
            self,
            font=ctk.CTkFont(family="Consolas", size=12),
            wrap="word"
        )
        self.log_box.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)

        # Footer buttons
        btn_frame = ctk.CTkFrame(self, fg_color="transparent")
        btn_frame.pack(fill=tk.X, padx=20, pady=(0, 16))

        self.btn_cancel = ctk.CTkButton(
            btn_frame,
            text="Stop Processing",
            fg_color="#EF4444",
            hover_color="#DC2626",
            command=self._cancel
        )
        self.btn_cancel.pack(side=tk.RIGHT)

    def _cancel(self):
        self.is_running = False
        self.btn_cancel.configure(state="disabled", text="Stopping...")

    def _start_thread(self):
        self._msg_queue: queue.Queue = queue.Queue()
        thread = threading.Thread(target=self._worker_thread, daemon=True)
        thread.start()
        self.after(50, self._poll_queue)

    def _poll_queue(self):
        """Drains worker progress messages safely on the Tk main thread."""
        done = False
        while True:
            try:
                msg = self._msg_queue.get_nowait()
            except queue.Empty:
                break
            kind = msg[0]
            if kind == "log":
                self._log(msg[1])
            elif kind == "status":
                self.status_lbl.configure(text=msg[1])
            elif kind == "progress":
                self.progress_bar.set(msg[1])
            elif kind == "done":
                self._on_finish()
                done = True
                break
        if not done and self.winfo_exists():
            self.after(50, self._poll_queue)

    def _worker_thread(self):
        total = len(self.card_pairs)
        for i, card in enumerate(self.card_pairs, 1):
            if not self.is_running:
                self._msg_queue.put(("log", "\n⚠️ Processing stopped by user.\n"))
                break

            f_name = os.path.basename(card["front"])
            b_name = os.path.basename(card["back"]) if card["back"] else "None"
            self._msg_queue.put(("log", f"[{i}/{total}] Scanning: {f_name} (Back: {b_name})..."))
            self._msg_queue.put(("status", f"Processing card {i} of {total}..."))

            try:
                raw_text, lines, detections = OCREngine.extract_full_text(card["front"], card["back"])
                parsed = CardParser.parse(raw_text, lines, detections)

                record = {
                    "name": parsed.get("name", ""),
                    "designation": parsed.get("designation", ""),
                    "company": parsed.get("company", ""),
                    "phones": parsed.get("phones", ""),
                    "emails": parsed.get("emails", ""),
                    "website": parsed.get("website", ""),
                    "address": parsed.get("address", ""),
                    "sides": 2 if card["back"] else 1,
                    "front_path": card["front"],
                    "back_path": card["back"] or "",
                    "raw_text": raw_text,
                    "scanned_on": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                }

                ExcelManager.save_card(record)
                self.saved_count += 1
                desc = parsed.get("name") or parsed.get("company") or "Card"
                self._msg_queue.put(("log", f"   ✓ Saved: {desc}\n"))

            except Exception as ex:
                self._msg_queue.put(("log", f"   ❌ Error: {ex}\n"))

            # Update progress
            progress_frac = float(i) / float(total) if total > 0 else 1.0
            self._msg_queue.put(("progress", progress_frac))

        self._msg_queue.put(("done",))

    def _log(self, text: str):
        self.log_box.insert(tk.END, text + "\n")
        self.log_box.see(tk.END)

    def _on_finish(self):
        self.btn_cancel.configure(text="Close", fg_color="#3B82F6", hover_color="#2563EB", state="normal", command=self.destroy)
        self.status_lbl.configure(text=f"Batch complete! Successfully added {self.saved_count} cards to Excel.")
        if self.on_complete_callback:
            self.on_complete_callback(self.saved_count)

    @staticmethod
    def _group_images(folder: str, file_list: list[str]) -> list[dict]:
        """
        Pairs files like card1_front.jpg and card1_back.jpg into 2-sided cards.
        Standalone files are treated as 1-sided.
        """
        front_re = re.compile(r"^(.*?)[_.\-\s](?:front|f|side1|side_1|1|a)$", re.IGNORECASE)
        back_re = re.compile(r"^(.*?)[_.\-\s](?:back|b|side2|side_2|2|b)$", re.IGNORECASE)

        fronts = {}
        backs = {}
        singles = []

        for fname in sorted(file_list):
            full_p = os.path.join(folder, fname)
            stem, _ = os.path.splitext(fname)

            m_front = front_re.match(stem)
            m_back = back_re.match(stem)

            if m_front:
                base = m_front.group(1).lower()
                fronts[base] = full_p
            elif m_back:
                base = m_back.group(1).lower()
                backs[base] = full_p
            else:
                singles.append(full_p)

        paired = []
        all_bases = set(fronts.keys()) | set(backs.keys())
        for base in sorted(all_bases):
            f = fronts.get(base)
            b = backs.get(base)
            if f and b:
                paired.append({"front": f, "back": b})
            elif f:
                paired.append({"front": f, "back": None})
            elif b:
                paired.append({"front": b, "back": None})

        for s in singles:
            paired.append({"front": s, "back": None})

        return paired
