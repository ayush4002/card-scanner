"""
================================================================================
                    LOCAL BUSINESS CARD SCANNER & EXCEL ORGANIZER
================================================================================
A 100% local Windows desktop application that scans business cards (single-sided
or two-sided) using Tesseract OCR, parses contact information using smart regex
and heuristic rules, and organizes everything into a neatly formatted Excel file.

No cloud APIs. No internet connection required after initial setup. Everything
runs entirely on your local machine.

--------------------------------------------------------------------------------
SETUP & PREREQUISITES
--------------------------------------------------------------------------------
1. Python Version:
   - Python 3.9 or higher is required. (Python 3.11+ recommended)

2. Install Python Packages:
   Run the following command in PowerShell or Command Prompt:
       pip install pytesseract pillow openpyxl

3. Install Tesseract OCR for Windows:
   This application auto-detects Tesseract at:
       C:\\Program Files\\Tesseract-OCR\\tesseract.exe
   It also checks common fallback locations (AppData, PATH, etc.).

   Installation Options:
   A) Via Windows Package Manager (Winget) - Quickest:
      Open PowerShell / Command Prompt and run:
          winget install UB-Mannheim.TesseractOCR
   B) Via Official Windows Installer:
      Download the installer from:
          https://github.com/UB-Mannheim/tesseract/wiki
      Run the .exe installer and accept the default path (C:\\Program Files\\Tesseract-OCR).

4. Hindi Language Data (Optional but Recommended):
   The app automatically checks for Hindi language support and uses "eng+hin"
   if available, or falls back to "eng".
   - During Tesseract installation, expand "Additional language data (download)"
     and check "Hindi".
   - Or download "hin.traineddata" from:
         https://github.com/tesseract-ocr/tessdata_fast/raw/main/hin.traineddata
     and place it into:
         C:\\Program Files\\Tesseract-OCR\\tessdata\\

--------------------------------------------------------------------------------
HOW TO RUN
--------------------------------------------------------------------------------
Run the script from its directory:
    python card_scanner.py

--------------------------------------------------------------------------------
KEY FEATURES
--------------------------------------------------------------------------------
- Single-Sided & Two-Sided Scanning:
  - Check "This card has 2 sides (front + back)" to scan both faces.
  - Automatically merges text from both sides for unified parsing.
- Image Preprocessing:
  - Fixes smartphone camera EXIF rotation.
  - Converts to grayscale and applies autocontrast.
  - Upscales small business cards to ~2000px for optimal OCR recognition.
- Smart Heuristic & Regex Extraction:
  - Phone(s): Indian (+91) & International, 10 to 13 digits.
  - Email(s) & Website(s): Robust validation and normalization.
  - Designation: Comprehensive executive, managerial, and professional keywords.
  - Company: Business structure indicators (Pvt Ltd, LLP, Enterprises, etc.).
  - Address: 6-digit Indian PIN codes & urban/street keywords.
  - Name: Heuristic selection from leftover 2-4 word alphabetic lines.
- Fully Editable Fields:
  - Review and adjust all parsed fields in the GUI before saving.
  - Full raw OCR text view with one-click copy.
- Professional Excel Storage:
  - Saves to business_cards.xlsx in the script directory.
  - Sheet name: "Cards", bold styled headers, frozen top row, auto column widths.
  - Non-destructive append mode; never overwrites existing records.
  - Friendly PermissionError handling if the spreadsheet is open in Excel.
- Optional Extras Included:
  - Batch Mode: Process an entire folder of cards at once, automatically
    pairing files like card1_front.jpg and card1_back.jpg.
  - Export Options: Export current card or entire dataset to vCard (.vcf)
    and CSV for 1-click import into Google Contacts, Outlook, or smartphone.
================================================================================
"""

import os
import sys
import re
import csv
import shutil
import datetime
import threading
import subprocess
from pathlib import Path
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, scrolledtext

# Third-party imports
try:
    from PIL import Image, ImageTk, ImageOps
except ImportError:
    Image = None
    ImageTk = None
    ImageOps = None

try:
    import pytesseract
except ImportError:
    pytesseract = None

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    openpyxl = None


# ==============================================================================
# CONFIGURATION & CONSTANTS
# ==============================================================================

APP_TITLE = "Business Card Scanner & Excel Organizer"
DEFAULT_EXCEL_FILENAME = "business_cards.xlsx"
SUPPORTED_IMAGE_EXTENSIONS = (".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".webp")

# Target scale for OCR image preprocessing
OCR_TARGET_MAX_DIM = 2000

# Excel columns configuration: (Column Title, Default Width)
EXCEL_COLUMNS = [
    ("Name", 22),
    ("Designation", 24),
    ("Company", 28),
    ("Phone(s)", 24),
    ("Email(s)", 28),
    ("Website", 24),
    ("Address", 38),
    ("Sides", 10),
    ("Front Image", 35),
    ("Back Image", 35),
    ("Raw Text", 42),
    ("Scanned On", 20),
]

# Keywords for Designation detection
DESIGNATION_KEYWORDS = [
    "managing director", "director", "executive director", "founder", "co-founder",
    "cofounder", "chief executive officer", "ceo", "chief technology officer",
    "cto", "chief financial officer", "cfo", "chief operating officer", "coo",
    "chief marketing officer", "cmo", "president", "vice president", "vp",
    "general manager", "gm", "assistant manager", "manager", "senior manager",
    "project manager", "product manager", "partner", "senior partner",
    "proprietor", "owner", "principal", "head of", "head", "lead", "team lead",
    "lead developer", "senior developer", "software engineer", "engineer",
    "architect", "consultant", "senior consultant", "advisor", "senior advisor",
    "specialist", "analyst", "business analyst", "officer", "associate",
    "executive", "sales executive", "marketing executive", "coordinator",
    "administrator", "representative", "agent", "advocate", "chartered accountant",
    "ca", "doctor", "dr.", "physician", "surgeon", "professor", "lecturer"
]

# Keywords for Company detection
COMPANY_KEYWORDS = [
    "pvt. ltd.", "pvt ltd", "private limited", "ltd.", "ltd", "limited",
    "llp", "llc", "inc.", "inc", "corp.", "corp", "corporation",
    "enterprises", "enterprise", "industries", "industry", "group of companies",
    "group", "solutions", "solution", "technologies", "technology", "tech",
    "infotech", "software", "systems", "system", "services", "service",
    "consultancy", "associates", "holdings", "holding", "agency", "studio",
    "works", "ventures", "venture", "international", "infra", "infrastructure",
    "trading", "traders", "brothers", "bros", "& co", "& company", "& sons",
    "foundation", "institute", "academy", "hospital", "clinic", "hotel",
    "hotels", "resort", "resorts", "bank", "jewellers", "builders", "developers",
    "logistics", "creations", "exports", "impex"
]

# Keywords for Address detection
ADDRESS_KEYWORDS = [
    "road", "rd", "rd.", "nagar", "sector", "sec", "sec.", "floor",
    "plot", "plot no", "shop", "shop no", "office", "office no", "booth",
    "flat", "building", "bldg", "bldg.", "bhawan", "tower", "complex",
    "plaza", "arcade", "enclave", "colony", "phase", "block", "street",
    "st", "st.", "lane", "gali", "marg", "bazaar", "bazar", "mandi",
    "industrial area", "ind. area", "riico", "midc", "gidc", "sidco", "sez",
    "opp", "opp.", "opposite", "near", "nr.", "behind", "beside",
    "next to", "above", "landmark", "jaipur", "delhi", "new delhi", "mumbai",
    "bengaluru", "bangalore", "hyderabad", "chennai", "kolkata", "pune",
    "ahmedabad", "gurgaon", "gurugram", "noida", "ghaziabad", "faridabad",
    "chandigarh", "lucknow", "kanpur", "indore", "bhopal", "surat", "vadodara",
    "nagpur", "patna", "ranchi", "rajasthan", "maharashtra", "gujarat",
    "karnataka", "tamil nadu", "uttar pradesh", "haryana", "punjab", "india",
    "pin", "pin:", "pincode", "zip", "zipcode"
]


# ==============================================================================
# TESSERACT AUTO-DETECTION & LANGUAGE MANAGER
# ==============================================================================

class TesseractManager:
    """Handles discovery of tesseract.exe on Windows and language configuration."""

    @staticmethod
    def find_tesseract_binary() -> str:
        """
        Auto-detect Tesseract OCR executable on Windows.
        Checks C:\\Program Files\\Tesseract-OCR\\tesseract.exe first per requirements,
        then common fallback locations and system PATH.
        """
        # Primary requirement location
        primary_win_path = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
        if os.path.isfile(primary_win_path):
            return primary_win_path

        # Secondary standard Windows locations
        candidates = [
            r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
            os.path.expandvars(r"%LOCALAPPDATA%\Tesseract-OCR\tesseract.exe"),
            os.path.expandvars(r"%ProgramFiles%\Tesseract-OCR\tesseract.exe"),
            os.path.expandvars(r"%ProgramFiles(x86)%\Tesseract-OCR\tesseract.exe"),
            os.path.expandvars(r"%APPDATA%\Tesseract-OCR\tesseract.exe"),
        ]

        # Check candidate locations
        for p in candidates:
            if p and os.path.isfile(p):
                return p

        # Check system PATH
        path_which = shutil.which("tesseract") or shutil.which("tesseract.exe")
        if path_which and os.path.isfile(path_which):
            return path_which

        # Check environment variable override
        env_cmd = os.environ.get("TESSERACT_CMD")
        if env_cmd and os.path.isfile(env_cmd):
            return env_cmd

        return ""

    @staticmethod
    def get_status() -> dict:
        """
        Returns a dictionary detailing Tesseract detection status, path,
        and available languages (including Hindi check).
        """
        if pytesseract is None:
            return {
                "installed": False,
                "path": "",
                "languages": [],
                "selected_lang": "eng",
                "has_hindi": False,
                "error": "pytesseract Python package is not installed. Run: pip install pytesseract"
            }

        binary_path = TesseractManager.find_tesseract_binary()
        if not binary_path:
            return {
                "installed": False,
                "path": "",
                "languages": [],
                "selected_lang": "eng",
                "has_hindi": False,
                "error": "Tesseract executable not found at C:\\Program Files\\Tesseract-OCR\\tesseract.exe or on PATH."
            }

        pytesseract.pytesseract.tesseract_cmd = binary_path

        # Detect installed languages
        languages = []
        has_hindi = False
        try:
            languages = pytesseract.get_languages()
            has_hindi = "hin" in languages
        except Exception:
            # Fallback check directly in tessdata folder
            tess_dir = os.path.dirname(binary_path)
            tessdata_dir = os.path.join(tess_dir, "tessdata")
            if os.path.isdir(tessdata_dir):
                if os.path.isfile(os.path.join(tessdata_dir, "hin.traineddata")):
                    has_hindi = True
                    languages.append("hin")
                if os.path.isfile(os.path.join(tessdata_dir, "eng.traineddata")):
                    languages.append("eng")

        selected_lang = "eng+hin" if has_hindi else "eng"

        return {
            "installed": True,
            "path": binary_path,
            "languages": languages,
            "selected_lang": selected_lang,
            "has_hindi": has_hindi,
            "error": ""
        }


# ==============================================================================
# IMAGE PREPROCESSING & OCR ENGINE
# ==============================================================================

class ImageProcessor:
    """Preprocesses images for optimal OCR accuracy using Pillow."""

    @staticmethod
    def preprocess(image_path: str) -> Image.Image:
        """
        1. Fix EXIF orientation (mobile camera photos).
        2. Convert to grayscale.
        3. Upscale small images to ~2000px longest dimension (LANCZOS resampling).
        4. Autocontrast for crisp text edges.
        """
        if not os.path.isfile(image_path):
            raise FileNotFoundError(f"Image not found: {image_path}")

        img = Image.open(image_path)

        # 1. Fix EXIF orientation
        try:
            img = ImageOps.exif_transpose(img)
        except Exception:
            pass

        # 2. Convert to grayscale
        gray = img.convert("L")

        # 3. Upscale small images so fine 7pt-10pt business card fonts are clear
        w, h = gray.size
        max_dim = max(w, h)
        if max_dim < OCR_TARGET_MAX_DIM and max_dim > 0:
            scale = OCR_TARGET_MAX_DIM / float(max_dim)
            new_w = int(round(w * scale))
            new_h = int(round(h * scale))
            # Resampling method compatible across Pillow versions
            resample = getattr(Image, "Resampling", Image).LANCZOS
            gray = gray.resize((new_w, new_h), resample=resample)

        # 4. Autocontrast to maximize contrast between text and background
        try:
            enhanced = ImageOps.autocontrast(gray, cutoff=1)
        except Exception:
            enhanced = gray

        return enhanced

    @staticmethod
    def run_ocr(image_path: str, lang: str = "eng") -> str:
        """Runs Tesseract OCR on the preprocessed image."""
        if pytesseract is None:
            raise RuntimeError("pytesseract package is missing. Install with: pip install pytesseract")

        # Ensure tesseract_cmd is configured
        if not pytesseract.pytesseract.tesseract_cmd or pytesseract.pytesseract.tesseract_cmd == "tesseract":
            bin_path = TesseractManager.find_tesseract_binary()
            if bin_path:
                pytesseract.pytesseract.tesseract_cmd = bin_path
            else:
                raise FileNotFoundError("Tesseract OCR executable was not found. Please install Tesseract.")

        processed = ImageProcessor.preprocess(image_path)
        # PSM 3: Fully automatic page segmentation (standard for business cards)
        # OEM 3: Default LSTM OCR engine
        custom_config = r"--oem 3 --psm 3"
        raw_text = pytesseract.image_to_string(processed, lang=lang, config=custom_config)
        return raw_text.strip()


# ==============================================================================
# CONTACT PARSER & HEURISTIC RULES
# ==============================================================================

class CardParser:
    """
    Extracts structured fields from raw OCR output using regular expressions
    and keyword heuristics tailored for business cards.
    """

    @staticmethod
    def clean_lines(raw_text: str) -> list[str]:
        """Splits raw text into stripped, non-empty lines with normalized whitespace."""
        cleaned = []
        for line in raw_text.splitlines():
            line_str = re.sub(r"\s+", " ", line).strip()
            # Normalize common OCR spacing glitches around @, www., and common domain endings
            line_str = re.sub(r"([A-Za-z0-9._%+-]+)\s*@\s*([A-Za-z0-9.-]+)", r"\1@\2", line_str)
            line_str = re.sub(r"\b(https?:\/\/|www\.)\s+", r"\1", line_str, flags=re.IGNORECASE)
            line_str = re.sub(r"\s*\.\s*(com|in|org|net|co\.in|co|io|ai|biz|info|gov|edu)\b", r".\1", line_str, flags=re.IGNORECASE)
            # Remove isolated random noise characters (e.g. single symbols)
            if len(line_str) > 1 or line_str.isalnum():
                cleaned.append(line_str)
        return cleaned

    @staticmethod
    def extract_emails(lines: list[str]) -> list[str]:
        """Extracts valid email addresses from text lines with OCR error correction."""
        emails = []
        email_re = re.compile(r"\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b")
        for line in lines:
            # 1. Standard pattern match
            for match in email_re.findall(line):
                cleaned = match.strip(".,;:()<>[]\"' ")
                if cleaned and cleaned not in emails:
                    emails.append(cleaned)

            # 2. Match labeled email (handles OCR reading 'Email' as 'Emait' or missing dot before TLD)
            label_match = re.search(r"(?:Email|E-mail|Mail|Emait)\s*[:\-]?\s*([A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+)", line, re.IGNORECASE)
            if label_match:
                cand = label_match.group(1).strip(".,;:()<>[]\"' ")
                # Fix missing dot before common TLD (e.g. user@domainin -> user@domain.in)
                m = re.match(r"^([A-Za-z0-9._%+-]+)@([A-Za-z0-9-]+?)(com|in|org|net|co)$", cand, re.IGNORECASE)
                if m and "." not in m.group(2):
                    cand = f"{m.group(1)}@{m.group(2)}.{m.group(3)}"
                if cand and cand not in emails:
                    emails.append(cand)
        return emails

    @staticmethod
    def extract_websites(lines: list[str], found_emails: list[str]) -> list[str]:
        """
        Extracts website URLs and standalone domains, ignoring email domains.
        """
        websites = []
        # Pattern for http(s):// or www. or common domain extensions
        web_re = re.compile(
            r"(?i)\b(?:https?:\/\/|www\.)[a-z0-9_\-\.]+\.[a-z]{2,}(?:\/[^\s,;]*)?|"
            r"\b[a-z0-9_\-\.]+\.(?:com|org|in|net|co\.in|io|ai|biz|info|gov\.in|edu\.in|me|co|app|dev)(?:\/[^\s,;]*)?\b"
        )
        email_domains = [em.split("@")[-1].lower() for em in found_emails if "@" in em]

        for line in lines:
            # Strip emails from line first to prevent extracting email domain as website
            temp_line = re.sub(r"\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b", " ", line)

            # Check for explicit website label (e.g. Website: or Web: or URL:)
            label_match = re.search(r"(?:Website|Web|URL|Site)\s*[:\-]?\s*([^\s,;]+)", temp_line, re.IGNORECASE)
            if label_match:
                candidate = label_match.group(1).strip(".,;:()<>[]\"' ")
                # Normalize wwwv. or wwww. -> www.
                candidate = re.sub(r"^www[a-z]?[\.:,\s]*", "www.", candidate, flags=re.IGNORECASE)
                if candidate.lower().startswith("www.") and "." not in candidate[4:]:
                    fixed_body = re.sub(r"(?<=[a-zA-Z0-9]{3})(com|in|org|net|co)$", r".\1", candidate[4:], flags=re.IGNORECASE)
                    candidate = f"www.{fixed_body}"
                if "." in candidate and candidate.lower() not in [w.lower() for w in websites]:
                    websites.append(candidate)
                    continue

            for match in web_re.findall(temp_line):
                cleaned = match.strip(".,;:()<>[]\"' ")
                lower_cleaned = cleaned.lower()
                # Check if it's just the exact domain of an already detected email
                if lower_cleaned in email_domains and not lower_cleaned.startswith(("http", "www")):
                    continue
                # Normalize and ensure valid format
                if "." in cleaned and lower_cleaned not in [w.lower() for w in websites]:
                    websites.append(cleaned)
        return websites

    @staticmethod
    def extract_phones(lines: list[str]) -> list[str]:
        """
        Extracts phone numbers supporting +91, Indian 10-digit mobile,
        landlines with STD codes, and international formats (10 to 13 digits).
        Excludes 6-digit PIN codes.
        """
        phones = []
        # Pattern matching potential telephone sequences
        phone_pattern = re.compile(
            r"(?:\+?\d{1,3}[\s\-\.]?)?(?:\(?\d{2,5}\)?[\s\-\.]?)?\d{3,5}[\s\-\.]?\d{3,5}"
        )

        for line in lines:
            for match in phone_pattern.findall(line):
                candidate = match.strip(" ,;:-/|")
                digits = re.sub(r"\D", "", candidate)
                # Keep phones with 10 to 13 digits
                if 10 <= len(digits) <= 13:
                    # Ignore sequential repetition or dummy numbers like 0000000000
                    if len(set(digits)) > 1:
                        # Clean up formatting
                        formatted = candidate
                        # If plain 10 digits starting with 6-9, standard Indian mobile
                        if len(digits) == 10 and digits[0] in "6789" and not candidate.startswith("+"):
                            formatted = f"+91 {digits[:5]} {digits[5:]}"
                        elif len(digits) == 12 and digits.startswith("91") and not candidate.startswith("+"):
                            formatted = f"+91 {digits[2:7]} {digits[7:]}"

                        if formatted not in phones and not any(digits == re.sub(r"\D", "", p) for p in phones):
                            phones.append(formatted)
        return phones

    @staticmethod
    def guess_designation(lines: list[str]) -> str:
        """Guesses designation from lines matching executive/managerial keywords."""
        for line in lines:
            lower = line.lower()
            for kw in DESIGNATION_KEYWORDS:
                # Word boundary match for short acronyms like CEO, MD, VP, GM, CA
                pattern = rf"\b{re.escape(kw)}\b" if len(kw) <= 3 else re.escape(kw)
                if re.search(pattern, lower):
                    # Clean out common prefixes
                    cleaned = re.sub(r"^(?:Designation|Post|Role|Title)\s*[:\-]\s*", "", line, flags=re.IGNORECASE).strip()
                    # Do not treat full company names as designations
                    if not any(ck in lower for ck in ["pvt ltd", "ltd.", "limited", "enterprises", "industries"]):
                        return cleaned
        return ""

    @staticmethod
    def guess_company(lines: list[str], guessed_designation: str) -> str:
        """Guesses company name from lines matching corporate structure keywords."""
        for line in lines:
            if line == guessed_designation:
                continue
            lower = line.lower()
            for kw in COMPANY_KEYWORDS:
                pattern = rf"\b{re.escape(kw)}\b" if len(kw) <= 4 else re.escape(kw)
                if re.search(pattern, lower):
                    cleaned = re.sub(r"^(?:Company|Firm|M\/s\.?|Org)\s*[:\-]\s*", "", line, flags=re.IGNORECASE).strip()
                    return cleaned

        # Fallback heuristic: check the very first 2 lines for uppercase prominent header
        for line in lines[:2]:
            if line != guessed_designation and len(line) >= 4 and len(line.split()) <= 6:
                # If mostly uppercase or title case
                words = line.split()
                if all(w.isupper() for w in words if w.isalpha()):
                    return line
        return ""

    @staticmethod
    def guess_address(lines: list[str], excluded_lines: set) -> str:
        """
        Guesses address lines by checking for 6-digit Indian PIN codes
        or street/city address keywords.
        """
        addr_lines = []
        pin_re = re.compile(r"\b[1-9][0-9]{5}\b|\b[1-9][0-9]{2}\s?[0-9]{3}\b")

        header_skip_patterns = [
            r"^(?:our\s+)?(?:factory\s*&?\s*)?(?:registered|regd\.?|corporate|head|branch|zonal|regional)\s+office\b",
            r"^office\s*[:\-]?$",
            r"^address\s*[:\-]?$"
        ]

        for line in lines:
            if line in excluded_lines:
                continue
            lower = line.lower()
            has_pin = bool(pin_re.search(line))
            has_addr_kw = any(re.search(rf"\b{re.escape(kw)}\b", lower) for kw in ADDRESS_KEYWORDS)

            # Skip standalone office section headers if they do not contain street/PIN info
            if any(re.search(hp, lower) for hp in header_skip_patterns) and not has_pin:
                continue

            if has_pin or has_addr_kw:
                # Strip address label prefix if present
                clean_addr = re.sub(r"^(?:Address|Off(?:ice)?\.?|Regd\.?\s*Off(?:ice)?\.?|Add\.)\s*[:\-]\s*", "", line, flags=re.IGNORECASE).strip()
                if clean_addr and clean_addr not in addr_lines:
                    addr_lines.append(clean_addr)

        raw_addr = ", ".join(addr_lines)
        # Normalize double commas and extra spaces
        raw_addr = re.sub(r",\s*,+", ", ", raw_addr)
        raw_addr = re.sub(r"\s+", " ", raw_addr).strip(" ,")
        return raw_addr

    @staticmethod
    def guess_name(lines: list[str], used_lines: set, found_emails: list[str]) -> str:
        """
        Guesses Name as the first leftover line with 2 to 4 alphabetic words.
        """
        # Noise words to discard
        noise_words = {
            "phone", "mobile", "email", "website", "address", "fax", "tel", "mob",
            "office", "branch", "head", "visit", "www", "http", "https", "card",
            "call", "contact", "scan", "gstin", "pan", "cin", "iso"
        }

        for line in lines:
            if line in used_lines:
                continue

            # Skip lines with phone numbers, emails, websites, or digits
            if any(em.lower() in line.lower() for em in found_emails):
                continue
            if re.search(r"\d", line):
                continue
            if any(sym in line for sym in ["@", "http", "www.", ".com", ".in", "+"]):
                continue

            # Clean line and evaluate words
            clean = re.sub(r"^(?:Name|Mr\.?|Mrs\.?|Ms\.?|Shri\.?)\s*[:\-]\s*", "", line, flags=re.IGNORECASE).strip()
            words = clean.split()

            if 2 <= len(words) <= 4:
                # Check that every word is purely alphabetic (allowing initials like 'J.' or 'Dr.')
                is_valid = True
                for w in words:
                    stripped = w.rstrip(".").replace("-", "").replace("'", "")
                    if not stripped.isalpha() or stripped.lower() in noise_words:
                        is_valid = False
                        break

                if is_valid and len(clean) >= 4 and len(clean) <= 40:
                    return clean

        return ""

    @classmethod
    def parse(cls, raw_text: str) -> dict:
        """
        Master parsing method that coordinates extraction of all business card fields.
        """
        lines = cls.clean_lines(raw_text)

        emails = cls.extract_emails(lines)
        websites = cls.extract_websites(lines, emails)
        phones = cls.extract_phones(lines)
        designation = cls.guess_designation(lines)
        company = cls.guess_company(lines, designation)

        used_lines = {company, designation}
        for em in emails:
            for l in lines:
                if em in l:
                    used_lines.add(l)

        address = cls.guess_address(lines, used_lines)
        for part in address.split(", "):
            used_lines.add(part)

        name = cls.guess_name(lines, used_lines, emails)

        return {
            "name": name,
            "designation": designation,
            "company": company,
            "phones": ", ".join(phones),
            "emails": ", ".join(emails),
            "website": ", ".join(websites),
            "address": address,
            "raw_text": raw_text
        }


# ==============================================================================
# EXCEL STORAGE & FORMATTING MANAGER
# ==============================================================================

class ExcelManager:
    """Manages appending business card records to business_cards.xlsx."""

    @staticmethod
    def get_default_path() -> str:
        """Returns the full path to business_cards.xlsx next to this script."""
        base_dir = Path(__file__).resolve().parent
        return str(base_dir / DEFAULT_EXCEL_FILENAME)

    @staticmethod
    def save_card(data: dict, file_path: str = None) -> int:
        """
        Appends one row of card data to business_cards.xlsx.
        Creates file with bold headers, navy fill, and frozen top row if missing.
        Returns the new total count of saved cards.
        Raises PermissionError if file is locked in Excel.
        """
        if openpyxl is None:
            raise RuntimeError("openpyxl library is missing. Install with: pip install openpyxl")

        target_path = file_path or ExcelManager.get_default_path()
        file_exists = os.path.exists(target_path)

        if not file_exists:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Cards"

            # Create header row
            headers = [col[0] for col in EXCEL_COLUMNS]
            ws.append(headers)

            # Style header row
            header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
            header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
            header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
            thin_border = Border(
                left=Side(style="thin", color="CBD5E1"),
                right=Side(style="thin", color="CBD5E1"),
                top=Side(style="thin", color="CBD5E1"),
                bottom=Side(style="thin", color="CBD5E1")
            )

            ws.row_dimensions[1].height = 28
            for col_idx, (col_name, col_width) in enumerate(EXCEL_COLUMNS, 1):
                cell = ws.cell(row=1, column=col_idx)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = header_align
                cell.border = thin_border
                ws.column_dimensions[get_column_letter(col_idx)].width = col_width

            # Freeze top row
            ws.freeze_panes = "A2"
        else:
            wb = openpyxl.load_workbook(target_path)
            if "Cards" in wb.sheetnames:
                ws = wb["Cards"]
            else:
                ws = wb.create_sheet("Cards")
                headers = [col[0] for col in EXCEL_COLUMNS]
                ws.append(headers)
                ws.freeze_panes = "A2"

        # Construct row values matching EXCEL_COLUMNS order
        row_values = [
            data.get("name", ""),
            data.get("designation", ""),
            data.get("company", ""),
            data.get("phones", ""),
            data.get("emails", ""),
            data.get("website", ""),
            data.get("address", ""),
            data.get("sides", 1),
            data.get("front_path", ""),
            data.get("back_path", ""),
            data.get("raw_text", ""),
            data.get("scanned_on", datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ]

        ws.append(row_values)
        new_row_idx = ws.max_row
        ws.row_dimensions[new_row_idx].height = 22

        cell_border = Border(
            left=Side(style="thin", color="E2E8F0"),
            right=Side(style="thin", color="E2E8F0"),
            top=Side(style="thin", color="E2E8F0"),
            bottom=Side(style="thin", color="E2E8F0")
        )

        for col_idx in range(1, len(row_values) + 1):
            cell = ws.cell(row=new_row_idx, column=col_idx)
            cell.border = cell_border
            cell.alignment = Alignment(vertical="center", wrap_text=True)

        # Save workbook (may raise PermissionError if open in Excel)
        wb.save(target_path)
        total_cards = ws.max_row - 1
        return total_cards

    @staticmethod
    def get_saved_card_count(file_path: str = None) -> int:
        """Returns the total number of cards currently in the Excel file."""
        target_path = file_path or ExcelManager.get_default_path()
        if not os.path.exists(target_path) or openpyxl is None:
            return 0
        try:
            wb = openpyxl.load_workbook(target_path, read_only=True)
            if "Cards" in wb.sheetnames:
                ws = wb["Cards"]
                return max(0, ws.max_row - 1)
        except Exception:
            pass
        return 0


# ==============================================================================
# EXPORT HELPERS (vCard .vcf & CSV)
# ==============================================================================

class ExportManager:
    """Exports contact details to CSV and vCard (.vcf) format."""

    @staticmethod
    def generate_vcard(data: dict) -> str:
        """Generates standard vCard 3.0 string for one card."""
        name = data.get("name", "").strip() or "Business Contact"
        # Attempt simple First/Last split
        parts = name.split()
        first_name = parts[0] if parts else ""
        last_name = " ".join(parts[1:]) if len(parts) > 1 else ""

        vcard_lines = [
            "BEGIN:VCARD",
            "VERSION:3.0",
            f"N:{last_name};{first_name};;;",
            f"FN:{name}",
        ]

        if data.get("company"):
            vcard_lines.append(f"ORG:{data['company'].strip()}")
        if data.get("designation"):
            vcard_lines.append(f"TITLE:{data['designation'].strip()}")

        # Telephones
        for ph in data.get("phones", "").split(","):
            p = ph.strip()
            if p:
                vcard_lines.append(f"TEL;TYPE=CELL,VOICE:{p}")

        # Emails
        for em in data.get("emails", "").split(","):
            e = em.strip()
            if e:
                vcard_lines.append(f"EMAIL;TYPE=INTERNET,WORK:{e}")

        # Websites
        for wb in data.get("website", "").split(","):
            w = wb.strip()
            if w:
                if not w.startswith(("http://", "https://")):
                    w = f"https://{w}"
                vcard_lines.append(f"URL:{w}")

        # Address
        if data.get("address"):
            clean_addr = data["address"].replace(";", ",")
            vcard_lines.append(f"ADR;TYPE=WORK:;;{clean_addr};;;;")

        vcard_lines.append(f"NOTE:Scanned via Business Card Scanner on {data.get('scanned_on', datetime.datetime.now().strftime('%Y-%m-%d'))}")
        vcard_lines.append("END:VCARD")
        return "\n".join(vcard_lines) + "\n"

    @staticmethod
    def export_vcard(data: dict, output_file: str):
        """Writes single vCard file."""
        vcard_content = ExportManager.generate_vcard(data)
        with open(output_file, "w", encoding="utf-8") as f:
            f.write(vcard_content)

    @staticmethod
    def export_csv(cards_data: list[dict], output_file: str):
        """Exports multiple cards to a CSV file."""
        fieldnames = [c[0] for c in EXCEL_COLUMNS]
        with open(output_file, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=fieldnames)
            writer.writeheader()
            for c in cards_data:
                row = {
                    "Name": c.get("name", ""),
                    "Designation": c.get("designation", ""),
                    "Company": c.get("company", ""),
                    "Phone(s)": c.get("phones", ""),
                    "Email(s)": c.get("emails", ""),
                    "Website": c.get("website", ""),
                    "Address": c.get("address", ""),
                    "Sides": c.get("sides", 1),
                    "Front Image": c.get("front_path", ""),
                    "Back Image": c.get("back_path", ""),
                    "Raw Text": c.get("raw_text", ""),
                    "Scanned On": c.get("scanned_on", datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
                }
                writer.writerow(row)


# ==============================================================================
# MAIN TKINTER GUI APPLICATION
# ==============================================================================

class CardScannerApp(tk.Tk):
    """Modern Desktop GUI for Business Card Scanning and Excel Management."""

    def __init__(self):
        super().__init__()

        # Enable Windows DPI awareness if possible for crisp fonts
        self._set_dpi_awareness()

        # Window Setup
        self.title(APP_TITLE)
        self.geometry("1020x860")
        self.minsize(920, 720)
        self.configure(bg="#F1F5F9")

        # Session metrics
        self.saved_this_session = 0

        # State Variables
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

        # Image preview references to prevent GC
        self.front_preview_img = None
        self.back_preview_img = None

        # Check Tesseract setup
        self.tess_info = TesseractManager.get_status()

        # Build UI
        self._setup_styles()
        self._create_widgets()
        self._update_two_sided_state()

        # Initial Tesseract check notification
        self._check_tesseract_on_startup()

    def _set_dpi_awareness(self):
        """Sets Windows high-DPI scaling awareness."""
        if sys.platform.startswith("win"):
            try:
                import ctypes
                ctypes.windll.shcore.SetProcessDpiAwareness(1)
            except Exception:
                pass

    def _setup_styles(self):
        """Configures modern ttk styles."""
        self.style = ttk.Style(self)
        # Use 'clam' or 'vista' as standard theme
        try:
            self.style.theme_use("clam")
        except Exception:
            pass

        # Global fonts
        self.title_font = ("Segoe UI", 16, "bold")
        self.section_font = ("Segoe UI", 11, "bold")
        self.label_font = ("Segoe UI", 9, "bold")
        self.body_font = ("Segoe UI", 9)
        self.mono_font = ("Consolas", 9)

        # Style definitions
        self.style.configure(".", background="#F1F5F9", font=self.body_font)
        self.style.configure("Header.TFrame", background="#1E293B")
        self.style.configure("Card.TFrame", background="#FFFFFF", relief="flat")
        self.style.configure("Inner.TFrame", background="#FFFFFF")

        # Buttons
        self.style.configure("Primary.TButton", font=("Segoe UI", 10, "bold"), background="#2563EB", foreground="#FFFFFF")
        self.style.map("Primary.TButton", background=[("active", "#1D4ED8"), ("disabled", "#94A3B8")])

        self.style.configure("Success.TButton", font=("Segoe UI", 10, "bold"), background="#059669", foreground="#FFFFFF")
        self.style.map("Success.TButton", background=[("active", "#047857"), ("disabled", "#94A3B8")])

        self.style.configure("Secondary.TButton", font=("Segoe UI", 9), background="#E2E8F0", foreground="#1E293B")
        self.style.map("Secondary.TButton", background=[("active", "#CBD5E1")])

        self.style.configure("Action.TButton", font=("Segoe UI", 9, "bold"), background="#0F766E", foreground="#FFFFFF")
        self.style.map("Action.TButton", background=[("active", "#0D9488")])

        # Checkbutton
        self.style.configure("Modern.TCheckbutton", background="#FFFFFF", font=("Segoe UI", 10, "bold"), foreground="#1E293B")

    def _create_widgets(self):
        """Constructs the layout and all GUI controls."""
        # ======================================================================
        # 1. TOP HEADER BANNER
        # ======================================================================
        header_frame = tk.Frame(self, bg="#1E293B", height=65)
        header_frame.pack(fill=tk.X, side=tk.TOP)

        title_label = tk.Label(
            header_frame,
            text="📇 Business Card Scanner & Excel Organizer",
            font=self.title_font,
            fg="#FFFFFF",
            bg="#1E293B"
        )
        title_label.pack(side=tk.LEFT, padx=20, pady=12)

        subtitle_label = tk.Label(
            header_frame,
            text="100% Local OCR  •  Auto-detects Hindi & English  •  Appends to business_cards.xlsx",
            font=("Segoe UI", 9),
            fg="#94A3B8",
            bg="#1E293B"
        )
        subtitle_label.pack(side=tk.RIGHT, padx=20, pady=16)

        # ======================================================================
        # 2. STATUS BAR (BOTTOM)
        # ======================================================================
        status_bar = tk.Frame(self, bg="#E2E8F0", height=28, relief=tk.SUNKEN, bd=1)
        status_bar.pack(fill=tk.X, side=tk.BOTTOM)

        self.status_msg_label = tk.Label(
            status_bar,
            text="Ready",
            font=("Segoe UI", 8),
            bg="#E2E8F0",
            fg="#334155",
            anchor="w"
        )
        self.status_msg_label.pack(side=tk.LEFT, padx=12, fill=tk.X, expand=True)

        self.session_count_label = tk.Label(
            status_bar,
            text="Cards saved this session: 0",
            font=("Segoe UI", 8, "bold"),
            bg="#E2E8F0",
            fg="#0F766E"
        )
        self.session_count_label.pack(side=tk.RIGHT, padx=16)

        self.tess_status_label = tk.Label(
            status_bar,
            text=self._get_tess_status_text(),
            font=("Segoe UI", 8),
            bg="#E2E8F0",
            fg="#1E293B"
        )
        self.tess_status_label.pack(side=tk.RIGHT, padx=16)

        # ======================================================================
        # 3. ACTION BUTTONS BAR (ABOVE STATUS BAR)
        # ======================================================================
        action_bar = tk.Frame(self, bg="#CBD5E1", height=50)
        action_bar.pack(fill=tk.X, side=tk.BOTTOM, ipady=6)

        btn_container = tk.Frame(action_bar, bg="#CBD5E1")
        btn_container.pack(expand=True, fill=tk.X, padx=20)

        self.btn_save = tk.Button(
            btn_container,
            text="💾  Save to Excel",
            font=("Segoe UI", 10, "bold"),
            bg="#059669",
            fg="#FFFFFF",
            activebackground="#047857",
            activeforeground="#FFFFFF",
            relief=tk.FLAT,
            padx=16,
            pady=6,
            cursor="hand2",
            command=self.save_to_excel
        )
        self.btn_save.pack(side=tk.LEFT, padx=6)

        self.btn_open_excel = tk.Button(
            btn_container,
            text="📂  Open Excel File",
            font=("Segoe UI", 9, "bold"),
            bg="#0F766E",
            fg="#FFFFFF",
            activebackground="#0D9488",
            activeforeground="#FFFFFF",
            relief=tk.FLAT,
            padx=12,
            pady=6,
            cursor="hand2",
            command=self.open_excel_file
        )
        self.btn_open_excel.pack(side=tk.LEFT, padx=6)

        self.btn_clear = tk.Button(
            btn_container,
            text="🧹  Clear All",
            font=("Segoe UI", 9),
            bg="#64748B",
            fg="#FFFFFF",
            activebackground="#475569",
            activeforeground="#FFFFFF",
            relief=tk.FLAT,
            padx=12,
            pady=6,
            cursor="hand2",
            command=self.clear_fields
        )
        self.btn_clear.pack(side=tk.LEFT, padx=6)

        # Optional extras buttons
        self.btn_batch = tk.Button(
            btn_container,
            text="📦  Batch Process Folder...",
            font=("Segoe UI", 9, "bold"),
            bg="#4338CA",
            fg="#FFFFFF",
            activebackground="#3730A3",
            activeforeground="#FFFFFF",
            relief=tk.FLAT,
            padx=12,
            pady=6,
            cursor="hand2",
            command=self.open_batch_dialog
        )
        self.btn_batch.pack(side=tk.RIGHT, padx=6)

        self.btn_export = tk.Button(
            btn_container,
            text="📤  Export Contact (vCard / CSV)...",
            font=("Segoe UI", 9),
            bg="#334155",
            fg="#FFFFFF",
            activebackground="#1E293B",
            activeforeground="#FFFFFF",
            relief=tk.FLAT,
            padx=12,
            pady=6,
            cursor="hand2",
            command=self.export_contact_dialog
        )
        self.btn_export.pack(side=tk.RIGHT, padx=6)

        # ======================================================================
        # 4. MAIN WORKSPACE (SCROLLABLE OR DUAL-PANEL)
        # ======================================================================
        main_paned = ttk.PanedWindow(self, orient=tk.VERTICAL)
        main_paned.pack(fill=tk.BOTH, expand=True, padx=14, pady=10)

        # ----------------------------------------------------------------------
        # UPPER PANEL: IMAGE SELECTION & SIDES
        # ----------------------------------------------------------------------
        top_box = tk.LabelFrame(
            main_paned,
            text=" 1. Card Images & Scan Configuration ",
            font=self.section_font,
            bg="#FFFFFF",
            fg="#1E293B",
            padx=14,
            pady=10
        )
        main_paned.add(top_box, weight=0)

        # Checkbox for 2 sides
        chk_frame = tk.Frame(top_box, bg="#FFFFFF")
        chk_frame.pack(fill=tk.X, pady=(0, 10))

        self.chk_two_sided = ttk.Checkbutton(
            chk_frame,
            text="This card has 2 sides (front + back)",
            variable=self.two_sided_var,
            style="Modern.TCheckbutton",
            command=self._update_two_sided_state
        )
        self.chk_two_sided.pack(side=tk.LEFT)

        # Dual image selector layout (Front & Back)
        images_row = tk.Frame(top_box, bg="#FFFFFF")
        images_row.pack(fill=tk.X)

        # --- Front Picker Card ---
        self.front_card_frame = tk.Frame(images_row, bg="#F8FAFC", bd=1, relief=tk.SOLID)
        self.front_card_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 6), pady=4)

        f_header = tk.Label(self.front_card_frame, text="Front Side (Required)", font=self.label_font, bg="#F8FAFC", fg="#1E293B")
        f_header.pack(anchor="w", padx=10, pady=(8, 4))

        f_input_frame = tk.Frame(self.front_card_frame, bg="#F8FAFC")
        f_input_frame.pack(fill=tk.X, padx=10, pady=2)

        self.front_entry = ttk.Entry(f_input_frame, textvariable=self.front_path_var, font=self.body_font)
        self.front_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 6))

        self.btn_browse_front = ttk.Button(f_input_frame, text="Browse...", command=self.browse_front_image)
        self.btn_browse_front.pack(side=tk.RIGHT)

        # Front Thumbnail Preview
        self.front_preview_label = tk.Label(
            self.front_card_frame,
            text="No front image loaded\n(JPG, PNG, WEBP, TIF)",
            font=("Segoe UI", 8),
            bg="#E2E8F0",
            fg="#64748B",
            width=26,
            height=6,
            relief=tk.RIDGE
        )
        self.front_preview_label.pack(pady=8, padx=10)

        # --- Back Picker Card ---
        self.back_card_frame = tk.Frame(images_row, bg="#F8FAFC", bd=1, relief=tk.SOLID)
        self.back_card_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(6, 0), pady=4)

        self.b_header = tk.Label(self.back_card_frame, text="Back Side (Optional)", font=self.label_font, bg="#F8FAFC", fg="#1E293B")
        self.b_header.pack(anchor="w", padx=10, pady=(8, 4))

        f_input_back = tk.Frame(self.back_card_frame, bg="#F8FAFC")
        f_input_back.pack(fill=tk.X, padx=10, pady=2)

        self.back_entry = ttk.Entry(f_input_back, textvariable=self.back_path_var, font=self.body_font)
        self.back_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 6))

        self.btn_browse_back = ttk.Button(f_input_back, text="Browse...", command=self.browse_back_image)
        self.btn_browse_back.pack(side=tk.RIGHT)

        # Back Thumbnail Preview
        self.back_preview_label = tk.Label(
            self.back_card_frame,
            text="Disabled\n(Check 2 sides above)",
            font=("Segoe UI", 8),
            bg="#E2E8F0",
            fg="#94A3B8",
            width=26,
            height=6,
            relief=tk.RIDGE
        )
        self.back_preview_label.pack(pady=8, padx=10)

        # Extract Button Bar
        extract_bar = tk.Frame(top_box, bg="#FFFFFF")
        extract_bar.pack(fill=tk.X, pady=(10, 0))

        self.btn_extract = tk.Button(
            extract_bar,
            text="🔍  Extract Card Data (Run OCR)",
            font=("Segoe UI", 11, "bold"),
            bg="#2563EB",
            fg="#FFFFFF",
            activebackground="#1D4ED8",
            activeforeground="#FFFFFF",
            relief=tk.FLAT,
            padx=20,
            pady=8,
            cursor="hand2",
            command=self.start_extraction_thread
        )
        self.btn_extract.pack(side=tk.LEFT)

        self.extract_progress = ttk.Progressbar(extract_bar, mode="indeterminate", length=220)
        # Hidden until active

        # ----------------------------------------------------------------------
        # LOWER PANEL: EXTRACTED EDITABLE FIELDS & RAW TEXT
        # ----------------------------------------------------------------------
        bot_box = tk.LabelFrame(
            main_paned,
            text=" 2. Extracted Data (Review & Edit before saving) ",
            font=self.section_font,
            bg="#FFFFFF",
            fg="#1E293B",
            padx=14,
            pady=10
        )
        main_paned.add(bot_box, weight=1)

        fields_paned = ttk.PanedWindow(bot_box, orient=tk.HORIZONTAL)
        fields_paned.pack(fill=tk.BOTH, expand=True)

        # Left Column: Form Fields
        form_frame = tk.Frame(fields_paned, bg="#FFFFFF")
        fields_paned.add(form_frame, weight=3)

        # Form Grid Configuration
        form_frame.columnconfigure(1, weight=1)

        fields = [
            ("Name:", self.name_var, "Full Name of Contact"),
            ("Designation:", self.desig_var, "Role or Job Title (Director, Manager, etc.)"),
            ("Company:", self.comp_var, "Company or Organization"),
            ("Phone(s):", self.phones_var, "Phone / Mobile numbers (comma separated)"),
            ("Email(s):", self.emails_var, "Email addresses (comma separated)"),
            ("Website:", self.web_var, "Website or URL"),
            ("Address:", self.addr_var, "Postal Address / City / State / PIN"),
        ]

        for idx, (label_txt, var, tooltip) in enumerate(fields):
            lbl = tk.Label(form_frame, text=label_txt, font=self.label_font, bg="#FFFFFF", fg="#1E293B", anchor="e")
            lbl.grid(row=idx, column=0, sticky="e", padx=(0, 10), pady=6)

            entry = ttk.Entry(form_frame, textvariable=var, font=self.body_font)
            entry.grid(row=idx, column=1, sticky="ew", padx=(0, 10), pady=6)

        # Right Column: Raw OCR Text Box
        raw_frame = tk.Frame(fields_paned, bg="#FFFFFF")
        fields_paned.add(raw_frame, weight=2)

        raw_header = tk.Frame(raw_frame, bg="#FFFFFF")
        raw_header.pack(fill=tk.X, pady=(0, 4))

        raw_lbl = tk.Label(raw_header, text="Raw OCR Text Output:", font=self.label_font, bg="#FFFFFF", fg="#1E293B")
        raw_lbl.pack(side=tk.LEFT)

        btn_copy_raw = ttk.Button(raw_header, text="Copy Text", command=self.copy_raw_text)
        btn_copy_raw.pack(side=tk.RIGHT)

        self.raw_text_box = scrolledtext.ScrolledText(
            raw_frame,
            font=self.mono_font,
            wrap=tk.WORD,
            bg="#F8FAFC",
            fg="#0F172A",
            padx=8,
            pady=8
        )
        self.raw_text_box.pack(fill=tk.BOTH, expand=True)

    # ==========================================================================
    # UI STATE & PREVIEW HELPERS
    # ==========================================================================

    def _get_tess_status_text(self) -> str:
        """Returns human-readable OCR engine status for the status bar."""
        if not self.tess_info["installed"]:
            return "⚠️ Tesseract: Not Detected"
        langs_str = "+".join(self.tess_info.get("languages", ["eng"]))
        return f"✓ Tesseract: {self.tess_info['selected_lang']} ({langs_str})"

    def _check_tesseract_on_startup(self):
        """Displays a friendly startup warning if Tesseract is not installed."""
        if not self.tess_info["installed"]:
            self.set_status("⚠️ Tesseract OCR is not detected! Click Extract to see installation steps.", error=True)

    def _update_two_sided_state(self):
        """Toggles enabling/disabling the Back image picker."""
        is_two_sided = self.two_sided_var.get()
        if is_two_sided:
            self.back_entry.configure(state="normal")
            self.btn_browse_back.configure(state="normal")
            self.b_header.configure(text="Back Side (Required for 2-sided)", fg="#1E293B")
            if not self.back_path_var.get():
                self.back_preview_label.configure(text="No back image loaded\n(Browse to select)", fg="#64748B")
        else:
            self.back_entry.configure(state="disabled")
            self.btn_browse_back.configure(state="disabled")
            self.b_header.configure(text="Back Side (Disabled)", fg="#94A3B8")
            self.back_preview_label.configure(text="Disabled\n(Check 2 sides above)", fg="#94A3B8")

    def _load_thumbnail(self, image_path: str, target_size=(160, 95)) -> ImageTk.PhotoImage:
        """Loads and rescales an image for preview."""
        if not os.path.isfile(image_path) or Image is None or ImageTk is None:
            return None
        try:
            img = Image.open(image_path)
            try:
                img = ImageOps.exif_transpose(img)
            except Exception:
                pass
            img.thumbnail(target_size, Image.Resampling.LANCZOS)
            return ImageTk.PhotoImage(img)
        except Exception:
            return None

    def browse_front_image(self):
        """Opens file dialog for Front business card image."""
        ext_filter = " ".join([f"*{ext}" for ext in SUPPORTED_IMAGE_EXTENSIONS])
        file_path = filedialog.askopenfilename(
            title="Select Front Business Card Image",
            filetypes=[("Card Images", ext_filter), ("All Files", "*.*")]
        )
        if file_path:
            self.front_path_var.set(file_path)
            thumb = self._load_thumbnail(file_path)
            if thumb:
                self.front_preview_img = thumb
                self.front_preview_label.configure(image=thumb, text="")
            else:
                self.front_preview_label.configure(image="", text=os.path.basename(file_path))
            self.set_status(f"Front image loaded: {os.path.basename(file_path)}")

    def browse_back_image(self):
        """Opens file dialog for Back business card image."""
        ext_filter = " ".join([f"*{ext}" for ext in SUPPORTED_IMAGE_EXTENSIONS])
        file_path = filedialog.askopenfilename(
            title="Select Back Business Card Image",
            filetypes=[("Card Images", ext_filter), ("All Files", "*.*")]
        )
        if file_path:
            self.back_path_var.set(file_path)
            thumb = self._load_thumbnail(file_path)
            if thumb:
                self.back_preview_img = thumb
                self.back_preview_label.configure(image=thumb, text="")
            else:
                self.back_preview_label.configure(image="", text=os.path.basename(file_path))
            self.set_status(f"Back image loaded: {os.path.basename(file_path)}")

    def set_status(self, message: str, error: bool = False):
        """Updates the status bar message."""
        self.status_msg_label.configure(
            text=message,
            fg="#DC2626" if error else "#334155"
        )

    def copy_raw_text(self):
        """Copies raw OCR text to system clipboard."""
        raw = self.raw_text_box.get("1.0", tk.END).strip()
        if raw:
            self.clipboard_clear()
            self.clipboard_append(raw)
            self.set_status("Raw text copied to clipboard!")
        else:
            self.set_status("No raw text to copy.")

    def clear_fields(self):
        """Resets all input fields, thumbnails, and preview boxes."""
        self.front_path_var.set("")
        self.back_path_var.set("")
        self.front_preview_img = None
        self.back_preview_img = None

        self.front_preview_label.configure(image="", text="No front image loaded\n(JPG, PNG, WEBP, TIF)")
        self._update_two_sided_state()

        self.name_var.set("")
        self.desig_var.set("")
        self.comp_var.set("")
        self.phones_var.set("")
        self.emails_var.set("")
        self.web_var.set("")
        self.addr_var.set("")

        self.raw_text_box.delete("1.0", tk.END)
        self.set_status("Cleared all fields. Ready for new card.")

    # ==========================================================================
    # EXTRACTION & OCR EXECUTION (MULTITHREADED)
    # ==========================================================================

    def start_extraction_thread(self):
        """Validates inputs and starts OCR extraction on a background thread."""
        # Check Tesseract installation first
        self.tess_info = TesseractManager.get_status()
        if not self.tess_info["installed"]:
            self._show_tesseract_missing_dialog()
            return

        front_path = self.front_path_var.get().strip()
        if not front_path or not os.path.isfile(front_path):
            messagebox.showwarning("Missing Image", "Please select a valid Front Card Image.")
            return

        is_two_sided = self.two_sided_var.get()
        back_path = self.back_path_var.get().strip()
        if is_two_sided and (not back_path or not os.path.isfile(back_path)):
            messagebox.showwarning(
                "Missing Back Image",
                "You checked 'This card has 2 sides (front + back)', but no back image is selected.\n\n"
                "Please select the back image, or uncheck the 2-sided option."
            )
            return

        # Disable button and show progress
        self.btn_extract.configure(state="disabled", text="⏳ Extracting Data...")
        self.extract_progress.pack(side=tk.LEFT, padx=12)
        self.extract_progress.start(10)
        self.set_status("Running OCR and parsing card details...")

        # Run background thread
        thread = threading.Thread(
            target=self._run_ocr_extraction,
            args=(front_path, back_path if is_two_sided else None),
            daemon=True
        )
        thread.start()

    def _run_ocr_extraction(self, front_path: str, back_path: str = None):
        """Worker thread executing preprocessing, OCR, and parsing."""
        try:
            lang = self.tess_info.get("selected_lang", "eng")

            # OCR Front Side
            front_text = ImageProcessor.run_ocr(front_path, lang=lang)
            merged_raw = front_text

            # OCR Back Side if 2-sided
            if back_path:
                back_text = ImageProcessor.run_ocr(back_path, lang=lang)
                merged_raw = f"--- FRONT SIDE ---\n{front_text}\n\n--- BACK SIDE ---\n{back_text}"

            # Parse merged text
            parsed = CardParser.parse(merged_raw)

            # Update GUI safely on main thread
            self.after(0, self._on_extraction_complete, parsed, merged_raw)

        except Exception as ex:
            self.after(0, self._on_extraction_error, str(ex))

    def _on_extraction_complete(self, parsed: dict, full_raw: str):
        """Callback on main thread when OCR finishes successfully."""
        self.name_var.set(parsed.get("name", ""))
        self.desig_var.set(parsed.get("designation", ""))
        self.comp_var.set(parsed.get("company", ""))
        self.phones_var.set(parsed.get("phones", ""))
        self.emails_var.set(parsed.get("emails", ""))
        self.web_var.set(parsed.get("website", ""))
        self.addr_var.set(parsed.get("address", ""))

        self.raw_text_box.delete("1.0", tk.END)
        self.raw_text_box.insert(tk.END, full_raw)

        # Reset button & progress
        self.extract_progress.stop()
        self.extract_progress.pack_forget()
        self.btn_extract.configure(state="normal", text="🔍  Extract Card Data (Run OCR)")
        self.set_status("Card data extracted successfully! Review and edit if needed.")

    def _on_extraction_error(self, err_msg: str):
        """Callback on main thread if an error occurs during OCR."""
        self.extract_progress.stop()
        self.extract_progress.pack_forget()
        self.btn_extract.configure(state="normal", text="🔍  Extract Card Data (Run OCR)")
        self.set_status(f"Extraction failed: {err_msg}", error=True)
        messagebox.showerror("OCR Error", f"Failed to extract card data:\n\n{err_msg}")

    # ==========================================================================
    # SAVE TO EXCEL & LOCK HANDLING
    # ==========================================================================

    def save_to_excel(self):
        """Appends the current card details to business_cards.xlsx."""
        front_path = self.front_path_var.get().strip()
        back_path = self.back_path_var.get().strip() if self.two_sided_var.get() else ""

        # Warn if empty card
        if not front_path and not self.name_var.get() and not self.comp_var.get():
            messagebox.showwarning("No Data", "No card data found to save. Please load a card and extract first.")
            return

        card_data = {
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

        # Attempt to save with retry on PermissionError (file locked by Excel)
        while True:
            try:
                total_cards = ExcelManager.save_card(card_data)
                self.saved_this_session += 1
                self.session_count_label.configure(text=f"Cards saved this session: {self.saved_this_session}")
                self.set_status(f"✓ Saved '{card_data['name'] or card_data['company'] or 'Card'}' to business_cards.xlsx (Total cards: {total_cards})")
                messagebox.showinfo(
                    "Success",
                    f"Business card successfully saved to:\n{ExcelManager.get_default_path()}\n\n"
                    f"Cards saved this session: {self.saved_this_session}\nTotal cards in Excel: {total_cards}"
                )
                break

            except PermissionError:
                retry = messagebox.askretrycancel(
                    "Excel File Is Open",
                    f"The Excel file '{DEFAULT_EXCEL_FILENAME}' is currently open in Microsoft Excel or another program.\n\n"
                    "Please save and close the file in Excel, then click 'Retry' to finish saving."
                )
                if not retry:
                    self.set_status("Save canceled by user (file was locked).", error=True)
                    break

            except Exception as ex:
                messagebox.showerror("Save Error", f"An unexpected error occurred while saving:\n\n{ex}")
                self.set_status(f"Save failed: {ex}", error=True)
                break

    def open_excel_file(self):
        """Opens business_cards.xlsx in default spreadsheet viewer."""
        excel_path = ExcelManager.get_default_path()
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
            self.set_status(f"Opened {DEFAULT_EXCEL_FILENAME}")
        except Exception as ex:
            messagebox.showerror("Open File Error", f"Could not open Excel file:\n\n{ex}")

    # ==========================================================================
    # ERROR DIALOGS & INSTALLATION GUIDES
    # ==========================================================================

    def _show_tesseract_missing_dialog(self):
        """Friendly dialog providing clear instructions to install Tesseract OCR."""
        win = tk.Toplevel(self)
        win.title("Tesseract OCR Not Detected")
        win.geometry("640x480")
        win.configure(bg="#FFFFFF")
        win.transient(self)
        win.grab_set()

        header = tk.Frame(win, bg="#DC2626", height=50)
        header.pack(fill=tk.X)
        tk.Label(
            header,
            text="⚠️ Tesseract OCR Is Required",
            font=("Segoe UI", 13, "bold"),
            fg="#FFFFFF",
            bg="#DC2626"
        ).pack(side=tk.LEFT, padx=16, pady=10)

        body = tk.Frame(win, bg="#FFFFFF", padx=20, pady=16)
        body.pack(fill=tk.BOTH, expand=True)

        info_text = (
            "This application runs 100% locally and requires Tesseract OCR on Windows.\n\n"
            "Default expected path:\n"
            "    C:\\Program Files\\Tesseract-OCR\\tesseract.exe\n\n"
            "HOW TO INSTALL (Choose either option):\n\n"
            "Option 1: Windows Package Manager (Quickest)\n"
            "    Open Command Prompt / PowerShell and run:\n"
            "    winget install UB-Mannheim.TesseractOCR\n\n"
            "Option 2: Official Installer\n"
            "    1. Download the installer from:\n"
            "       https://github.com/UB-Mannheim/tesseract/wiki\n"
            "    2. Run the installer and keep the default directory:\n"
            "       C:\\Program Files\\Tesseract-OCR\n"
            "    3. (Optional) Check 'Hindi' during setup for Hindi card support.\n\n"
            "If you already installed Tesseract in a custom location, click 'Locate tesseract.exe' below."
        )

        lbl = tk.Label(body, text=info_text, font=("Segoe UI", 9), justify=tk.LEFT, bg="#FFFFFF", fg="#1E293B")
        lbl.pack(anchor="w")

        btn_bar = tk.Frame(win, bg="#F1F5F9", height=50)
        btn_bar.pack(fill=tk.X, side=tk.BOTTOM, ipady=8)

        def browse_custom_tesseract():
            custom_path = filedialog.askopenfilename(
                title="Locate tesseract.exe",
                filetypes=[("Executable", "tesseract.exe"), ("All Files", "*.*")]
            )
            if custom_path and os.path.isfile(custom_path):
                pytesseract.pytesseract.tesseract_cmd = custom_path
                self.tess_info = TesseractManager.get_status()
                self.tess_status_label.configure(text=self._get_tess_status_text())
                messagebox.showinfo("Tesseract Configured", f"Tesseract path successfully set to:\n{custom_path}")
                win.destroy()

        btn_locate = tk.Button(
            btn_bar,
            text="📁 Locate tesseract.exe...",
            font=("Segoe UI", 9, "bold"),
            bg="#2563EB",
            fg="#FFFFFF",
            relief=tk.FLAT,
            padx=12,
            pady=4,
            command=browse_custom_tesseract
        )
        btn_locate.pack(side=tk.LEFT, padx=16)

        btn_close = tk.Button(
            btn_bar,
            text="Close",
            font=("Segoe UI", 9),
            bg="#64748B",
            fg="#FFFFFF",
            relief=tk.FLAT,
            padx=12,
            pady=4,
            command=win.destroy
        )
        btn_close.pack(side=tk.RIGHT, padx=16)

    # ==========================================================================
    # OPTIONAL EXTRA 1: BATCH PROCESSING MODAL
    # ==========================================================================

    def open_batch_dialog(self):
        """Opens batch processing modal to parse a directory of business cards."""
        self.tess_info = TesseractManager.get_status()
        if not self.tess_info["installed"]:
            self._show_tesseract_missing_dialog()
            return

        folder = filedialog.askdirectory(title="Select Folder Containing Business Card Images")
        if not folder:
            return

        # Scan folder for images
        all_files = [f for f in os.listdir(folder) if f.lower().endswith(SUPPORTED_IMAGE_EXTENSIONS)]
        if not all_files:
            messagebox.showinfo("No Images Found", f"No supported card images found in:\n{folder}")
            return

        # Pair front and back images
        card_pairs = self._group_batch_images(folder, all_files)

        # Create batch progress window
        batch_win = tk.Toplevel(self)
        batch_win.title(f"Batch Processing - {len(card_pairs)} Cards Found")
        batch_win.geometry("620x460")
        batch_win.configure(bg="#FFFFFF")
        batch_win.transient(self)
        batch_win.grab_set()

        lbl_top = tk.Label(
            batch_win,
            text=f"Processing {len(card_pairs)} cards from:\n{folder}",
            font=self.section_font,
            bg="#FFFFFF",
            fg="#1E293B",
            justify=tk.LEFT
        )
        lbl_top.pack(anchor="w", padx=16, pady=12)

        prog_bar = ttk.Progressbar(batch_win, maximum=len(card_pairs), length=580)
        prog_bar.pack(padx=16, pady=6)

        log_box = scrolledtext.ScrolledText(batch_win, font=self.mono_font, bg="#F8FAFC", height=14)
        log_box.pack(fill=tk.BOTH, expand=True, padx=16, pady=10)

        lbl_status = tk.Label(batch_win, text="Starting batch processing...", font=("Segoe UI", 9), bg="#FFFFFF", fg="#64748B")
        lbl_status.pack(anchor="w", padx=16, pady=(0, 10))

        def run_batch():
            saved_count = 0
            lang = self.tess_info.get("selected_lang", "eng")

            for i, card in enumerate(card_pairs, 1):
                f_name = os.path.basename(card["front"])
                b_name = os.path.basename(card["back"]) if card["back"] else "None"
                msg = f"[{i}/{len(card_pairs)}] Scanning {f_name} (Back: {b_name})...\n"
                log_box.insert(tk.END, msg)
                log_box.see(tk.END)

                try:
                    front_text = ImageProcessor.run_ocr(card["front"], lang=lang)
                    merged = front_text
                    if card["back"]:
                        back_text = ImageProcessor.run_ocr(card["back"], lang=lang)
                        merged = f"--- FRONT SIDE ---\n{front_text}\n\n--- BACK SIDE ---\n{back_text}"

                    parsed = CardParser.parse(merged)
                    card_record = {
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
                        "raw_text": merged,
                        "scanned_on": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    }

                    ExcelManager.save_card(card_record)
                    saved_count += 1
                    log_box.insert(tk.END, f"    ✓ Saved: {parsed.get('name') or parsed.get('company') or 'Card'}\n")
                    log_box.see(tk.END)

                except Exception as ex:
                    log_box.insert(tk.END, f"    ❌ Error: {ex}\n")
                    log_box.see(tk.END)

                prog_bar["value"] = i
                lbl_status.configure(text=f"Processed {i} of {len(card_pairs)} cards...")

            self.saved_this_session += saved_count
            self.session_count_label.configure(text=f"Cards saved this session: {self.saved_this_session}")
            self.set_status(f"Batch completed: {saved_count} cards added to business_cards.xlsx")
            lbl_status.configure(text=f"Finished! Successfully saved {saved_count} cards.", fg="#059669")
            messagebox.showinfo("Batch Complete", f"Successfully processed and saved {saved_count} cards to Excel!")

        thread = threading.Thread(target=run_batch, daemon=True)
        thread.start()

    def _group_batch_images(self, folder: str, file_list: list[str]) -> list[dict]:
        """
        Pairs files named like card1_front.jpg and card1_back.jpg as 2-sided cards.
        Standalone files are treated as 1-sided cards.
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

    # ==========================================================================
    # OPTIONAL EXTRA 2: EXPORT CONTACT MODAL (vCard / CSV)
    # ==========================================================================

    def export_contact_dialog(self):
        """Allows exporting the current card or entire dataset to vCard (.vcf) or CSV."""
        win = tk.Toplevel(self)
        win.title("Export Contact Data")
        win.geometry("480x280")
        win.configure(bg="#FFFFFF")
        win.transient(self)
        win.grab_set()

        tk.Label(
            win,
            text="Export Options",
            font=self.section_font,
            bg="#FFFFFF",
            fg="#1E293B"
        ).pack(anchor="w", padx=20, pady=(16, 8))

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

        def export_single_vcf():
            if not curr_data["name"] and not curr_data["company"]:
                messagebox.showwarning("Empty Card", "Current card has no Name or Company to export.")
                return
            default_name = f"{curr_data['name'] or curr_data['company']}.vcf"
            fpath = filedialog.asksaveasfilename(
                title="Save vCard",
                initialfile=default_name,
                defaultextension=".vcf",
                filetypes=[("vCard File", "*.vcf")]
            )
            if fpath:
                ExportManager.export_vcard(curr_data, fpath)
                messagebox.showinfo("Export Successful", f"vCard saved to:\n{fpath}")
                win.destroy()

        def export_single_csv():
            default_name = f"{curr_data['name'] or curr_data['company'] or 'card'}.csv"
            fpath = filedialog.asksaveasfilename(
                title="Save CSV",
                initialfile=default_name,
                defaultextension=".csv",
                filetypes=[("CSV File", "*.csv")]
            )
            if fpath:
                ExportManager.export_csv([curr_data], fpath)
                messagebox.showinfo("Export Successful", f"CSV saved to:\n{fpath}")
                win.destroy()

        btn_vcf = tk.Button(
            win,
            text="📇  Export Current Card to vCard (.vcf) [Contacts]",
            font=("Segoe UI", 10, "bold"),
            bg="#2563EB",
            fg="#FFFFFF",
            relief=tk.FLAT,
            padx=12,
            pady=8,
            command=export_single_vcf
        )
        btn_vcf.pack(fill=tk.X, padx=20, pady=8)

        btn_csv = tk.Button(
            win,
            text="📊  Export Current Card to CSV (.csv)",
            font=("Segoe UI", 10),
            bg="#0F766E",
            fg="#FFFFFF",
            relief=tk.FLAT,
            padx=12,
            pady=8,
            command=export_single_csv
        )
        btn_csv.pack(fill=tk.X, padx=20, pady=8)


# ==============================================================================
# MAIN ENTRY POINT
# ==============================================================================

def main():
    """Starts the Business Card Scanner application."""
    app = CardScannerApp()
    app.mainloop()


if __name__ == "__main__":
    main()
