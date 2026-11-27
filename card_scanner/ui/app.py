"""
Main Desktop Application Window using CustomTkinter.
Provides a clean, modern, native look and feel on Windows and macOS.
"""

import os
import sys
import queue
import datetime
import threading
import subprocess
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox

import customtkinter as ctk
from PIL import Image, ImageTk, ImageOps

from ..config import APP_NAME, APP_VERSION, SUPPORTED_IMAGE_EXTENSIONS
from ..settings_manager import SettingsManager
from ..ocr_engine import OCREngine
from ..parser import CardParser
from ..excel_manager import ExcelManager
from ..export_manager import ExportManager
from .batch_dialog import BatchDialog

# Configure default appearance
ctk.set_appearance_mode("System")  # System, Dark, Light
ctk.set_default_color_theme("blue")  # blue, green, dark-blue

class CardScannerApp(ctk.CTk):
    """Main window for Card Scanner."""

    def __init__(self):
        super().__init__()

        self.settings = SettingsManager()
        self.saved_this_session = 0
        self._ocr_queue: queue.Queue = queue.Queue()

        # Window configuration
        self.title(f"{APP_NAME} v{APP_VERSION}")
        self.geometry("1060x860")
        self.minsize(940, 720)

        # Set App Icon
        self._set_app_icon()

        # Observable variables
        self.two_sided_var = tk.BooleanVar(value=False)
        self.front_path_var = tk.StringVar(value="")
        self.back_path_var = tk.StringVar(value="")

        self.name_var = tk.StringVar(value="")
        self.desig_var = tk.StringVar(value="")
        self.comp_var = tk.StringVar(value="")
        self.phones_var = tk.StringVar(value="")
        self.emails_var = tk.StringVar(value="")
        self.web_var = tk.StringVar(value="")
        self.addr_var = tk.StringVar(value="")

        # Image preview references
        self.front_preview_img = None
        self.back_preview_img = None

        # Build UI
        self._build_header()
        self._build_save_location_bar()
        self._build_main_workspace()
        self._build_action_bar()
        self._build_status_bar()

        # Update initial picker states
        self._on_two_sided_toggle()

    def _set_app_icon(self):
        """Sets application window icon cross-platform."""
        assets_dir = Path(__file__).resolve().parent.parent / "assets"
        ico_path = assets_dir / "icon.ico"
        png_path = assets_dir / "icon.png"

        if sys.platform.startswith("win") and ico_path.is_file():
            try:
                self.iconbitmap(str(ico_path))
                return
            except Exception:
                pass

        if png_path.is_file():
            try:
                img = Image.open(png_path)
                photo = ImageTk.PhotoImage(img)
                self.iconphoto(False, photo)
            except Exception:
                pass

    # ==========================================================================
    # UI BUILDERS
    # ==========================================================================

    def _build_header(self):
        """Top navigation and branding banner."""
        header = ctk.CTkFrame(self, corner_radius=0, height=65)
        header.pack(fill=tk.X, side=tk.TOP)

        # Title & Subtitle container
        title_frame = ctk.CTkFrame(header, fg_color="transparent")
        title_frame.pack(side=tk.LEFT, padx=20, pady=10)

        title_lbl = ctk.CTkLabel(
            title_frame,
            text=f"📇  {APP_NAME}",
            font=ctk.CTkFont(family="Segoe UI", size=20, weight="bold")
        )
        title_lbl.pack(anchor="w")

        sub_lbl = ctk.CTkLabel(
            title_frame,
            text="100% Offline AI Business Card Scanner  •  Powered by RapidOCR & ONNX",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color="gray"
        )
        sub_lbl.pack(anchor="w")

        # Theme Selector (Light / Dark / System)
        theme_frame = ctk.CTkFrame(header, fg_color="transparent")
        theme_frame.pack(side=tk.RIGHT, padx=20, pady=14)

        theme_lbl = ctk.CTkLabel(theme_frame, text="Appearance:", font=ctk.CTkFont(size=12))
        theme_lbl.pack(side=tk.LEFT, padx=(0, 8))

        self.theme_menu = ctk.CTkOptionMenu(
            theme_frame,
            values=["System", "Dark", "Light"],
            command=self._change_theme,
            width=100
        )
        self.theme_menu.set(self.settings.get("theme", "System"))
        self.theme_menu.pack(side=tk.LEFT)

    def _change_theme(self, choice: str):
        ctk.set_appearance_mode(choice)
        self.settings.set("theme", choice)

    def _build_save_location_bar(self):
        """Displays target Excel location with one-click change."""
        bar = ctk.CTkFrame(self, height=36, corner_radius=6)
        bar.pack(fill=tk.X, padx=16, pady=(10, 4))

        lbl = ctk.CTkLabel(
            bar,
            text="📍 Target Excel File:",
            font=ctk.CTkFont(size=12, weight="bold")
        )
        lbl.pack(side=tk.LEFT, padx=(14, 6))

        self.excel_path_label = ctk.CTkLabel(
            bar,
            text=self.settings.get_excel_path(),
            font=ctk.CTkFont(size=12),
            text_color="#3B82F6",
            anchor="w"
        )
        self.excel_path_label.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=4)

        btn_change = ctk.CTkButton(
            bar,
            text="Change Location...",
            width=130,
            height=26,
            command=self.change_excel_location
        )
        btn_change.pack(side=tk.RIGHT, padx=10, pady=4)

    def _build_main_workspace(self):
        """Builds scrollable/resizable container with two main sections."""
        scroll_container = ctk.CTkScrollableFrame(self, corner_radius=8)
        scroll_container.pack(fill=tk.BOTH, expand=True, padx=16, pady=8)

        # ----------------------------------------------------------------------
        # SECTION 1: CARD IMAGE PICKERS & EXTRACTION
        # ----------------------------------------------------------------------
        box_images = ctk.CTkFrame(scroll_container)
        box_images.pack(fill=tk.X, pady=(0, 10), padx=4)

        # Top Row: Checkbox
        row_chk = ctk.CTkFrame(box_images, fg_color="transparent")
        row_chk.pack(fill=tk.X, padx=16, pady=(12, 6))

        self.chk_two_sided = ctk.CTkCheckBox(
            row_chk,
            text="This card has 2 sides (front + back)",
            variable=self.two_sided_var,
            font=ctk.CTkFont(size=14, weight="bold"),
            command=self._on_two_sided_toggle
        )
        self.chk_two_sided.pack(side=tk.LEFT)

        # Side-by-side Pickers (Front & Back)
        row_pickers = ctk.CTkFrame(box_images, fg_color="transparent")
        row_pickers.pack(fill=tk.X, padx=16, pady=6)

        # --- Front Picker ---
        self.frame_front = ctk.CTkFrame(row_pickers)
        self.frame_front.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 8), pady=4)

        lbl_f = ctk.CTkLabel(self.frame_front, text="Front Side (Required)", font=ctk.CTkFont(size=13, weight="bold"))
        lbl_f.pack(anchor="w", padx=12, pady=(10, 4))

        f_input = ctk.CTkFrame(self.frame_front, fg_color="transparent")
        f_input.pack(fill=tk.X, padx=12, pady=4)

        self.entry_front = ctk.CTkEntry(f_input, textvariable=self.front_path_var, placeholder_text="Choose front image...")
        self.entry_front.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 6))

        btn_browse_f = ctk.CTkButton(f_input, text="Browse...", width=80, command=self.browse_front_image)
        btn_browse_f.pack(side=tk.RIGHT)

        self.front_preview = ctk.CTkLabel(
            self.frame_front,
            text="No image selected\n(JPG, PNG, WEBP, TIF)",
            width=200,
            height=110,
            corner_radius=6,
            fg_color=("gray85", "gray20")
        )
        self.front_preview.pack(pady=10, padx=12)

        # --- Back Picker ---
        self.frame_back = ctk.CTkFrame(row_pickers)
        self.frame_back.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(8, 0), pady=4)

        self.lbl_b = ctk.CTkLabel(self.frame_back, text="Back Side (Optional)", font=ctk.CTkFont(size=13, weight="bold"))
        self.lbl_b.pack(anchor="w", padx=12, pady=(10, 4))

        b_input = ctk.CTkFrame(self.frame_back, fg_color="transparent")
        b_input.pack(fill=tk.X, padx=12, pady=4)

        self.entry_back = ctk.CTkEntry(b_input, textvariable=self.back_path_var, placeholder_text="Choose back image...")
        self.entry_back.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 6))

        self.btn_browse_b = ctk.CTkButton(b_input, text="Browse...", width=80, command=self.browse_back_image)
        self.btn_browse_b.pack(side=tk.RIGHT)

        self.back_preview = ctk.CTkLabel(
            self.frame_back,
            text="Disabled\n(Check 2 sides above)",
            width=200,
            height=110,
            corner_radius=6,
            fg_color=("gray85", "gray20")
        )
        self.back_preview.pack(pady=10, padx=12)

        # Action: Extract button & progress bar
        extract_bar = ctk.CTkFrame(box_images, fg_color="transparent")
        extract_bar.pack(fill=tk.X, padx=16, pady=(8, 14))

        self.btn_extract = ctk.CTkButton(
            extract_bar,
            text="🔍  Extract Card Data (Run OCR)",
            font=ctk.CTkFont(size=14, weight="bold"),
            height=38,
            command=self.start_extraction
        )
        self.btn_extract.pack(side=tk.LEFT, padx=(0, 14))

        self.progress_bar = ctk.CTkProgressBar(extract_bar, mode="indeterminate", width=220)
        # Hidden until active

        # ----------------------------------------------------------------------
        # SECTION 2: EXTRACTED FIELDS & RAW TEXT
        # ----------------------------------------------------------------------
        box_fields = ctk.CTkFrame(scroll_container)
        box_fields.pack(fill=tk.BOTH, expand=True, pady=4, padx=4)

        fields_header = ctk.CTkLabel(
            box_fields,
            text="Extracted Information (Review and edit before saving)",
            font=ctk.CTkFont(size=14, weight="bold")
        )
        fields_header.pack(anchor="w", padx=16, pady=(12, 6))

        content_row = ctk.CTkFrame(box_fields, fg_color="transparent")
        content_row.pack(fill=tk.BOTH, expand=True, padx=16, pady=6)

        # Form fields column
        form_col = ctk.CTkFrame(content_row, fg_color="transparent")
        form_col.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 10))

        self.field_entries = {}
        form_items = [
            ("name", "Name:", self.name_var),
            ("designation", "Designation:", self.desig_var),
            ("company", "Company:", self.comp_var),
            ("phones", "Phone(s):", self.phones_var),
            ("emails", "Email(s):", self.emails_var),
            ("website", "Website:", self.web_var),
            ("address", "Address:", self.addr_var),
        ]

        for field_key, label_text, var in form_items:
            row = ctk.CTkFrame(form_col, fg_color="transparent")
            row.pack(fill=tk.X, pady=3)

            lbl = ctk.CTkLabel(row, text=label_text, width=95, anchor="e", font=ctk.CTkFont(weight="bold"))
            lbl.pack(side=tk.LEFT, padx=(0, 8))

            ent = ctk.CTkEntry(row, textvariable=var)
            ent.pack(side=tk.LEFT, fill=tk.X, expand=True)
            self.field_entries[field_key] = ent

        # Raw Text Column
        raw_col = ctk.CTkFrame(content_row, width=320)
        raw_col.pack(side=tk.RIGHT, fill=tk.BOTH, padx=(10, 0))

        raw_top = ctk.CTkFrame(raw_col, fg_color="transparent")
        raw_top.pack(fill=tk.X, pady=(6, 4), padx=8)

        lbl_raw = ctk.CTkLabel(raw_top, text="Raw OCR Output:", font=ctk.CTkFont(weight="bold"))
        lbl_raw.pack(side=tk.LEFT)

        btn_copy = ctk.CTkButton(raw_top, text="Copy Text", width=70, height=24, command=self.copy_raw_text)
        btn_copy.pack(side=tk.RIGHT)

        self.raw_text_box = ctk.CTkTextbox(raw_col, font=ctk.CTkFont(family="Consolas", size=11), wrap="word")
        self.raw_text_box.pack(fill=tk.BOTH, expand=True, padx=8, pady=(0, 8))

    def _build_action_bar(self):
        """Action toolbar with Save, Open, Clear, Batch, Export."""
        bar = ctk.CTkFrame(self, height=52)
        bar.pack(fill=tk.X, side=tk.BOTTOM, padx=16, pady=(4, 6))

        # Save to Excel (Primary Accent)
        self.btn_save = ctk.CTkButton(
            bar,
            text="💾  Save to Excel",
            font=ctk.CTkFont(size=13, weight="bold"),
            fg_color="#059669",
            hover_color="#047857",
            height=34,
            command=self.save_to_excel
        )
        self.btn_save.pack(side=tk.LEFT, padx=8, pady=8)

        # Open Excel File
        btn_open = ctk.CTkButton(
            bar,
            text="📂  Open Excel File",
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color="#0D9488",
            hover_color="#0F766E",
            height=34,
            command=self.open_excel_file
        )
        btn_open.pack(side=tk.LEFT, padx=6, pady=8)

        # Clear All
        btn_clear = ctk.CTkButton(
            bar,
            text="🧹  Clear All",
            font=ctk.CTkFont(size=12),
            fg_color="#64748B",
            hover_color="#475569",
            height=34,
            command=self.clear_fields
        )
        btn_clear.pack(side=tk.LEFT, padx=6, pady=8)

        # Batch Processing
        btn_batch = ctk.CTkButton(
            bar,
            text="📦  Batch Mode...",
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color="#4F46E5",
            hover_color="#4338CA",
            height=34,
            command=self.open_batch_dialog
        )
        btn_batch.pack(side=tk.RIGHT, padx=8, pady=8)

        # Export (vCard / CSV)
        btn_export = ctk.CTkButton(
            bar,
            text="📤  Export...",
            font=ctk.CTkFont(size=12),
            fg_color="#334155",
            hover_color="#1E293B",
            height=34,
            command=self.open_export_dialog
        )
        btn_export.pack(side=tk.RIGHT, padx=6, pady=8)

    def _build_status_bar(self):
        """Bottom status bar with session metrics."""
        bar = ctk.CTkFrame(self, height=26, corner_radius=0)
        bar.pack(fill=tk.X, side=tk.BOTTOM)

        self.status_label = ctk.CTkLabel(
            bar,
            text="Ready",
            font=ctk.CTkFont(size=11),
            anchor="w"
        )
        self.status_label.pack(side=tk.LEFT, padx=14)

        self.session_count_label = ctk.CTkLabel(
            bar,
            text="Session: 0 cards saved",
            font=ctk.CTkFont(size=11, weight="bold"),
            text_color="#10B981"
        )
        self.session_count_label.pack(side=tk.RIGHT, padx=14)

        engine_lbl = ctk.CTkLabel(
            bar,
            text="✓ RapidOCR: Ready (100% Offline)",
            font=ctk.CTkFont(size=11),
            text_color="gray"
        )
        engine_lbl.pack(side=tk.RIGHT, padx=16)

    # ==========================================================================
    # EVENT HANDLERS & PICKERS
    # ==========================================================================

    def _on_two_sided_toggle(self):
        is_two_sided = self.two_sided_var.get()
        if is_two_sided:
            self.entry_back.configure(state="normal")
            self.btn_browse_b.configure(state="normal")
            self.lbl_b.configure(text="Back Side (Required for 2-sided)")
            if not self.back_path_var.get():
                self.back_preview.configure(image=None, text="No image selected\n(Browse to select)")
        else:
            self.entry_back.configure(state="disabled")
            self.btn_browse_b.configure(state="disabled")
            self.lbl_b.configure(text="Back Side (Disabled)")
            self.back_preview.configure(image=None, text="Disabled\n(Check 2 sides above)")

    def _load_ctk_image(self, file_path: str, max_size=(180, 100)):
        if not os.path.isfile(file_path):
            return None
        try:
            img = Image.open(file_path)
            try:
                img = ImageOps.exif_transpose(img)
            except Exception:
                pass
            img.thumbnail(max_size, Image.Resampling.LANCZOS)
            return ctk.CTkImage(light_image=img, dark_image=img, size=img.size)
        except Exception:
            return None

    def browse_front_image(self):
        last_dir = self.settings.get("last_import_dir", "")
        ext_filter = " ".join([f"*{e}" for e in SUPPORTED_IMAGE_EXTENSIONS])
        path = filedialog.askopenfilename(
            title="Select Front Business Card Image",
            initialdir=last_dir or None,
            filetypes=[("Card Images", ext_filter), ("All Files", "*.*")]
        )
        if path:
            self.front_path_var.set(path)
            self.settings.set("last_import_dir", os.path.dirname(path))
            ctk_img = self._load_ctk_image(path)
            if ctk_img:
                self.front_preview_img = ctk_img
                self.front_preview.configure(image=ctk_img, text="")
            else:
                self.front_preview.configure(image=None, text=os.path.basename(path))
            self.set_status(f"Loaded front: {os.path.basename(path)}")

    def browse_back_image(self):
        last_dir = self.settings.get("last_import_dir", "")
        ext_filter = " ".join([f"*{e}" for e in SUPPORTED_IMAGE_EXTENSIONS])
        path = filedialog.askopenfilename(
            title="Select Back Business Card Image",
            initialdir=last_dir or None,
            filetypes=[("Card Images", ext_filter), ("All Files", "*.*")]
        )
        if path:
            self.back_path_var.set(path)
            self.settings.set("last_import_dir", os.path.dirname(path))
            ctk_img = self._load_ctk_image(path)
            if ctk_img:
                self.back_preview_img = ctk_img
                self.back_preview.configure(image=ctk_img, text="")
            else:
                self.back_preview.configure(image=None, text=os.path.basename(path))
            self.set_status(f"Loaded back: {os.path.basename(path)}")

    def change_excel_location(self):
        """Allows selecting a custom destination for the Excel file."""
        curr_path = self.settings.get_excel_path()
        new_path = filedialog.asksaveasfilename(
            title="Select Excel File Location",
            initialdir=os.path.dirname(curr_path),
            initialfile=os.path.basename(curr_path),
            defaultextension=".xlsx",
            filetypes=[("Excel Spreadsheet", "*.xlsx")]
        )
        if new_path:
            self.settings.set_excel_path(new_path)
            self.excel_path_label.configure(text=new_path)
            self.set_status(f"Updated Excel location to: {new_path}")

    def set_status(self, message: str, error: bool = False):
        self.status_label.configure(
            text=message,
            text_color="#EF4444" if error else ("#1E293B", "#F8FAFC")
        )

    def copy_raw_text(self):
        txt = self.raw_text_box.get("1.0", tk.END).strip()
        if txt:
            self.clipboard_clear()
            self.clipboard_append(txt)
            self.set_status("Raw text copied to clipboard!")
        else:
            self.set_status("No raw text to copy.")

    def clear_fields(self):
        self.front_path_var.set("")
        self.back_path_var.set("")
        self.front_preview.configure(image=None, text="No image selected\n(JPG, PNG, WEBP, TIF)")
        self._on_two_sided_toggle()

        self.name_var.set("")
        self.desig_var.set("")
        self.comp_var.set("")
        self.phones_var.set("")
        self.emails_var.set("")
        self.web_var.set("")
        self.addr_var.set("")

        self.raw_text_box.delete("1.0", tk.END)
        self.set_status("Cleared all fields.")

    # ==========================================================================
    # OCR EXTRACTION (BACKGROUND THREAD)
    # ==========================================================================

    def start_extraction(self):
        front_path = self.front_path_var.get().strip()
        if not front_path or not os.path.isfile(front_path):
            messagebox.showwarning("Missing Image", "Please choose a valid Front Card Image.")
            return

        is_two_sided = self.two_sided_var.get()
        back_path = self.back_path_var.get().strip()
        if is_two_sided and (not back_path or not os.path.isfile(back_path)):
            messagebox.showwarning(
                "Missing Back Image",
                "You enabled 'This card has 2 sides (front + back)', but no back image is selected.\n\n"
                "Please select the back image or uncheck the 2-sided option."
            )
            return

        self.btn_extract.configure(state="disabled", text="⏳ Running RapidOCR...")
        self.progress_bar.pack(side=tk.LEFT)
        self.progress_bar.start()
        self.set_status("Running 100% offline OCR extraction...")

        # Drain any stale messages before starting
        while not self._ocr_queue.empty():
            try:
                self._ocr_queue.get_nowait()
            except queue.Empty:
                break

        thread = threading.Thread(
            target=self._run_ocr_thread,
            args=(front_path, back_path if is_two_sided else None),
            daemon=True
        )
        thread.start()
        self.after(50, self._poll_ocr_queue)

    def _run_ocr_thread(self, front_path: str, back_path: str = None):
        try:
            raw_text, lines, detections = OCREngine.extract_full_text(front_path, back_path)
            parsed = CardParser.parse(raw_text, lines, detections)
            self._ocr_queue.put(("ok", parsed, raw_text))
        except Exception as ex:
            self._ocr_queue.put(("err", str(ex)))

    def _poll_ocr_queue(self):
        """Polls background OCR results safely on the Tk main thread."""
        try:
            msg = self._ocr_queue.get_nowait()
        except queue.Empty:
            self.after(50, self._poll_ocr_queue)
            return

        if msg[0] == "ok":
            self._on_extraction_success(msg[1], msg[2])
        else:
            self._on_extraction_error(msg[1])

    def _on_extraction_success(self, parsed: dict, raw_text: str):
        field_values = {
            "name": parsed.get("name", ""),
            "designation": parsed.get("designation", ""),
            "company": parsed.get("company", ""),
            "phones": parsed.get("phones", ""),
            "emails": parsed.get("emails", ""),
            "website": parsed.get("website", ""),
            "address": parsed.get("address", ""),
        }
        var_map = {
            "name": self.name_var,
            "designation": self.desig_var,
            "company": self.comp_var,
            "phones": self.phones_var,
            "emails": self.emails_var,
            "website": self.web_var,
            "address": self.addr_var,
        }
        for key, val in field_values.items():
            var_map[key].set(val)
            ent = self.field_entries.get(key)
            if ent is not None and ent.get() != val:
                ent.delete(0, tk.END)
                ent.insert(0, val)

        self.raw_text_box.delete("1.0", tk.END)
        self.raw_text_box.insert(tk.END, raw_text)

        self.progress_bar.stop()
        self.progress_bar.pack_forget()
        self.btn_extract.configure(state="normal", text="🔍  Extract Card Data (Run OCR)")
        self.set_status("Card data extracted! Review and adjust any fields before saving.")
        self.update_idletasks()

    def _on_extraction_error(self, err_msg: str):
        self.progress_bar.stop()
        self.progress_bar.pack_forget()
        self.btn_extract.configure(state="normal", text="🔍  Extract Card Data (Run OCR)")
        self.set_status(f"Extraction failed: {err_msg}", error=True)
        messagebox.showerror("OCR Error", f"Extraction failed:\n\n{err_msg}")

    # ==========================================================================
    # EXCEL OPERATIONS & PERMISSION HANDLING
    # ==========================================================================

    def save_to_excel(self):
        front_path = self.front_path_var.get().strip()
        back_path = self.back_path_var.get().strip() if self.two_sided_var.get() else ""

        if not front_path and not self.name_var.get() and not self.comp_var.get():
            messagebox.showwarning("No Data", "No card details found to save. Please scan a card first.")
            return

        record = {
            "name": self.name_var.get().strip(),
            "designation": self.desig_var.get().strip(),
            "company": self.comp_var.get().strip(),
            "phones": self.phones_var.get().strip(),
            "emails": self.emails_var.get().strip(),
            "website": self.web_var.get().strip(),
            "address": self.addr_var.get().strip(),
            "sides": 2 if self.two_sided_var.get() else 1,
            "front_path": front_path,
            "back_path": back_path,
            "raw_text": self.raw_text_box.get("1.0", tk.END).strip(),
            "scanned_on": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        }

        excel_path = self.settings.get_excel_path()

        while True:
            try:
                total_cards = ExcelManager.save_card(record, excel_path)
                self.saved_this_session += 1
                self.session_count_label.configure(text=f"Session: {self.saved_this_session} cards saved")
                title = record["name"] or record["company"] or "Card"
                self.set_status(f"✓ Saved '{title}' to {os.path.basename(excel_path)} (Total: {total_cards})")
                messagebox.showinfo(
                    "Card Saved",
                    f"Successfully saved to:\n{excel_path}\n\n"
                    f"Cards saved this session: {self.saved_this_session}\nTotal cards in Excel: {total_cards}"
                )
                break

            except PermissionError:
                retry = messagebox.askretrycancel(
                    "Excel File Open",
                    f"The Excel file '{os.path.basename(excel_path)}' is currently open in another program (e.g. Microsoft Excel).\n\n"
                    "Please save and close the spreadsheet, then click 'Retry'."
                )
                if not retry:
                    self.set_status("Save canceled (file is locked).", error=True)
                    break

            except Exception as ex:
                messagebox.showerror("Save Error", f"Failed to save card:\n\n{ex}")
                self.set_status(f"Save error: {ex}", error=True)
                break

    def open_excel_file(self):
        excel_path = self.settings.get_excel_path()
        if not os.path.isfile(excel_path):
            messagebox.showinfo(
                "File Not Found",
                f"The Excel file has not been created yet:\n{excel_path}\n\n"
                "Extract and save at least one business card first."
            )
            return

        try:
            if sys.platform.startswith("win"):
                os.startfile(excel_path)
            elif sys.platform.startswith("darwin"):
                subprocess.Popen(["open", excel_path])
            else:
                subprocess.Popen(["xdg-open", excel_path])
            self.set_status(f"Opened {os.path.basename(excel_path)}")
        except Exception as ex:
            messagebox.showerror("Open File Error", f"Could not open Excel file:\n\n{ex}")

    # ==========================================================================
    # BATCH & EXPORT DIALOGS
    # ==========================================================================

    def open_batch_dialog(self):
        last_dir = self.settings.get("last_batch_dir", "")
        folder = filedialog.askdirectory(title="Select Folder with Card Images", initialdir=last_dir or None)
        if not folder:
            return

        self.settings.set("last_batch_dir", folder)
        BatchDialog(self, folder, on_complete_callback=self._on_batch_complete)

    def _on_batch_complete(self, count: int):
        self.saved_this_session += count
        self.session_count_label.configure(text=f"Session: {self.saved_this_session} cards saved")
        self.set_status(f"Batch completed: Added {count} cards to Excel.")

    def open_export_dialog(self):
        win = ctk.CTkToplevel(self)
        win.title("Export Options")
        win.geometry("420x240")
        win.transient(self)
        win.grab_set()

        curr_data = {
            "name": self.name_var.get().strip(),
            "designation": self.desig_var.get().strip(),
            "company": self.comp_var.get().strip(),
            "phones": self.phones_var.get().strip(),
            "emails": self.emails_var.get().strip(),
            "website": self.web_var.get().strip(),
            "address": self.addr_var.get().strip(),
            "sides": 2 if self.two_sided_var.get() else 1,
            "front_path": self.front_path_var.get().strip(),
            "back_path": self.back_path_var.get().strip(),
            "raw_text": self.raw_text_box.get("1.0", tk.END).strip(),
            "scanned_on": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        }

        lbl = ctk.CTkLabel(win, text="Export Contact", font=ctk.CTkFont(size=16, weight="bold"))
        lbl.pack(anchor="w", padx=20, pady=(16, 8))

        def export_vcf():
            if not curr_data["name"] and not curr_data["company"]:
                messagebox.showwarning("Empty Card", "Current card has no Name or Company to export.")
                return
            default_name = f"{curr_data['name'] or curr_data['company']}.vcf"
            fpath = filedialog.asksaveasfilename(
                title="Save vCard",
                initialfile=default_name,
                defaultextension=".vcf",
                filetypes=[("vCard Contact", "*.vcf")]
            )
            if fpath:
                ExportManager.export_vcard_file(curr_data, fpath)
                messagebox.showinfo("Export Complete", f"vCard saved to:\n{fpath}")
                win.destroy()

        def export_csv():
            default_name = f"{curr_data['name'] or curr_data['company'] or 'card'}.csv"
            fpath = filedialog.asksaveasfilename(
                title="Save CSV",
                initialfile=default_name,
                defaultextension=".csv",
                filetypes=[("CSV Spreadsheet", "*.csv")]
            )
            if fpath:
                ExportManager.export_csv_file([curr_data], fpath)
                messagebox.showinfo("Export Complete", f"CSV saved to:\n{fpath}")
                win.destroy()

        btn_vcf = ctk.CTkButton(
            win,
            text="📇  Export Current Card to vCard (.vcf) [Contacts]",
            height=36,
            command=export_vcf
        )
        btn_vcf.pack(fill=tk.X, padx=20, pady=8)

        btn_csv = ctk.CTkButton(
            win,
            text="📊  Export Current Card to CSV (.csv)",
            height=36,
            fg_color="#0F766E",
            hover_color="#0D9488",
            command=export_csv
        )
        btn_csv.pack(fill=tk.X, padx=20, pady=8)
