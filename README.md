# Card Scanner 📇
### Cross-Platform Offline Desktop Business Card Scanner & Excel Organizer
**Supported Platforms:** Windows 10/11 (64-bit) & macOS (Intel `x86_64` and Apple Silicon `arm64`)

**Card Scanner** is a standalone, installable desktop application built with Python, CustomTkinter, and RapidOCR. It scans single-sided and two-sided physical business cards, extracts contact details using neural text recognition, and organizes the data into an Excel spreadsheet.

**100% Offline & Zero External Dependencies:**
- **No Python Required**: Distributed as a native installer (`CardScannerSetup.exe` on Windows) and drag-and-drop disk image (`Card-Scanner-macOS.dmg` on Mac).
- **No Tesseract Required**: Powered by **RapidOCR** with embedded ONNX neural network models bundled directly inside the application binary.
- **Privacy-First**: Operates completely offline with zero telemetry and zero cloud API calls.

---

## 🚀 Quick Start for End Users

### Windows 10 / 11 Installation
1. Download **`CardScannerSetup.exe`** from the [Releases](https://github.com/cardscanner/card-scanner/releases) page.
2. Double-click the installer and follow the setup wizard.
3. Launch **Card Scanner** from your Start Menu or Desktop shortcut.

### macOS (Apple Silicon M1/M2/M3/M4 & Intel) Installation
1. Download **`Card-Scanner-macOS.dmg`** from the [Releases](https://github.com/cardscanner/card-scanner/releases) page.
2. Double-click the `.dmg` file.
3. Drag **Card Scanner.app** into your `/Applications` folder.

---

## 🛡️ First-Launch Instructions for Unsigned Applications

Because open-source releases do not carry expensive commercial signing certificates ($400+/year), your operating system's security filter will show a prompt on first launch. This is normal and only happens once.

### Windows (Microsoft Defender SmartScreen)
1. On first launch, Windows SmartScreen may show: *"Windows protected your PC"*.
2. Click **"More info"** (underlined text).
3. Click the **"Run anyway"** button.
4. The application starts normally and will not prompt you again.

### macOS (Apple Gatekeeper)
1. On first launch, macOS may show: *"Card Scanner cannot be opened because Apple cannot check it for malicious software"*.
2. Open **Finder** and navigate to your **Applications** folder.
3. **Right-click (or Control-click)** on `Card Scanner.app` and select **Open**.
4. In the dialog box that appears, click **Open**.
5. *Alternative method*: Open **System Settings** → **Privacy & Security** → Scroll down to the *Security* section → Click **"Open Anyway"** next to Card Scanner.

---

## ✨ Features Overview

| Feature | Description |
| :--- | :--- |
| **Two-Sided Scanning** | Check *"This card has 2 sides (front + back)"* to enable the back image picker and merge text from both faces. |
| **Pillow Preprocessing** | Auto-corrects mobile phone EXIF rotation, upscales small cards to ~2000px, and applies autocontrast for sharp OCR. |
| **Smart Information Extraction** | Automatically parses **Name**, **Designation**, **Company**, **Phone(s)** (+91 / Indian mobile / landline / international), **Email(s)**, **Website**, and **Address** (with 6-digit Indian PIN codes). |
| **Safe File Storage** | Saves `business_cards.xlsx` by default in your **Documents** folder (`~/Documents`), not in read-only program folders. |
| **Custom Save Location** | Click *"Change Location..."* to choose any custom folder or filename. The app remembers your preference in `settings.json`. |
| **PermissionError Protection** | If your Excel spreadsheet is open when you save, a friendly dialog lets you save and close Excel, then click *Retry*. |
| **Batch Processing Mode** | Pick an entire directory of cards. Files like `card1_front.jpg` and `card1_back.jpg` (or `-front`/`-back`, `_1`/`_2`) are paired as 2-sided cards. |
| **vCard & CSV Export** | Export contacts to standard `.vcf` (vCard 3.0) for 1-click import into Google Contacts, Apple Contacts, or Outlook. |
| **Modern GUI** | Built with CustomTkinter featuring Dark, Light, and System appearance modes with responsive design. |

---

## 📊 Excel Spreadsheet Structure

The generated Excel file contains a sheet named **`Cards`** formatted as follows:

| Column | Header | Description |
| :--- | :--- | :--- |
| **A** | `Name` | Contact person's full name |
| **B** | `Designation` | Job title (Director, CEO, Manager, etc.) |
| **C** | `Company` | Business / corporate name |
| **D** | `Phone(s)` | Formatted phone numbers (comma-separated) |
| **E** | `Email(s)` | Extracted email addresses |
| **F** | `Website` | Extracted website URL |
| **G** | `Address` | Street address, city, state, and PIN code |
| **H** | `Sides` | Number of sides scanned (`1` or `2`) |
| **I** | `Front Image` | Absolute file path to front card image |
| **J** | `Back Image` | Absolute file path to back card image (or blank) |
| **K** | `Raw Text` | Full raw text extracted by OCR engine |
| **L** | `Scanned On` | Date and time formatted as `YYYY-MM-DD HH:MM:SS` |

- **Header Styling**: Navy blue background (`#1F4E79`) with white bold text.
- **Frozen Header**: Row 1 is frozen (`A2`) so headers stay visible while scrolling.
- **Append Mode**: New scans are appended to the end of the sheet; existing data is never overwritten.

---

## 📂 Project Structure

```text
card-scanner/
├── card_scanner/
│   ├── __init__.py           # Package version & metadata
│   ├── config.py             # Constants, column widths, keyword dictionaries
│   ├── settings_manager.py   # platformdirs storage (OS config & Documents directory)
│   ├── ocr_engine.py         # RapidOCR offline engine & image preprocessing
│   ├── parser.py             # Contact extraction regex & layout heuristics
│   ├── excel_manager.py      # openpyxl manager, sheet formatting & error handling
│   ├── export_manager.py     # CSV and RFC 2426 vCard (.vcf) exporters
│   ├── assets/
│   │   ├── icon.ico          # Multi-resolution Windows icon (16x16 to 256x256)
│   │   ├── icon.icns         # High-resolution macOS icon
│   │   └── icon.png          # 512x512 Master PNG icon
│   └── ui/
│       ├── __init__.py
│       ├── app.py            # Main CustomTkinter desktop window
│       └── batch_dialog.py   # Batch processing progress modal
├── packaging/
│   ├── card_scanner.spec     # PyInstaller spec bundling RapidOCR models & assets
│   ├── installer.iss         # Inno Setup Windows installer script
│   └── build_mac_dmg.sh      # macOS DMG build script
├── .github/
│   └── workflows/
│       └── build.yml         # GitHub Actions automated release workflow
├── samples/                  # Sample test cards (front & back) and batch test folder
├── generate_icons.py         # Icon generation script
├── generate_samples.py       # Sample card generator utility
├── run.py                    # Application launcher
├── requirements.txt          # Python build dependencies
└── README.md                 # Complete documentation
```

---

## 🛠️ Development & Building from Source

### 1. Prerequisites
- Python 3.10, 3.11, or 3.12
- Git

### 2. Set Up Virtual Environment
```bash
# Clone the repository
git clone https://github.com/cardscanner/card-scanner.git
cd card-scanner

# Create and activate virtual environment
python -m venv venv

# Windows
venv\Scripts\activate

# macOS / Linux
source venv/bin/activate

# Install dependencies
pip install -r requirements.txt
```

### 3. Run Locally from Source
```bash
python run.py
```

---

## 🔨 Building Installers Locally

### On Windows (Build `CardScannerSetup.exe`)

1. **Build the Standalone Distribution**:
   ```powershell
   python -m PyInstaller --clean -y packaging/card_scanner.spec
   ```
   This generates the portable folder in `dist\Card Scanner\`.

2. **Compile the Installer with Inno Setup**:
   - Install [Inno Setup 6](https://jrsoftware.org/isdl.php) (or run `winget install JRSoftware.InnoSetup`).
   - Right-click `packaging\installer.iss` and click **"Compile"**, or run:
     ```cmd
     "C:\Program Files (x86)\Inno Setup 6\ISCC.exe" packaging\installer.iss
     ```
   - The final setup wizard **`CardScannerSetup.exe`** will be generated in `dist\`.

---

### On macOS (Build `Card-Scanner-macOS.dmg`)

1. **Make the Build Script Executable**:
   ```bash
   chmod +x packaging/build_mac_dmg.sh
   ```

2. **Run the Build**:
   ```bash
   ./packaging/build_mac_dmg.sh
   ```
   This builds `Card Scanner.app`, applies ad-hoc codesigning, and packages the drag-to-Applications disk image **`dist/Card-Scanner-macOS.dmg`**.

---

## 🤖 Automated CI/CD (GitHub Actions)

A GitHub Actions workflow is provided in [`.github/workflows/build.yml`](.github/workflows/build.yml).

- **Automated Matrix Builds**: Runs automatically on every push, pull request, and release tag on both:
  - `windows-latest`: Builds PyInstaller and compiles `CardScannerSetup.exe` using Inno Setup.
  - `macos-latest` (Apple Silicon M-series) & `macos-13` (Intel x86_64): Builds `Card Scanner.app` and packages `.dmg` images.
- **Automated Release**: Creating a git tag (e.g. `git tag v1.0.0 && git push origin v1.0.0`) automatically publishes a GitHub Release with all three installers attached.

---

## 📄 License
MIT License. Free for personal and commercial use.
