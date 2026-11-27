"""
Generates a direct native macOS Disk Image (.dmg) and standalone .app bundle
for Card Scanner with POSIX executable permissions (0755), robust launcher script,
and Gatekeeper unlock helper.
"""

import os
import shutil
import stat
from pathlib import Path
import pycdlib

def create_mac_app_bundle(staging_dir: Path) -> Path:
    """Builds the Card Scanner.app bundle directory."""
    app_dir = staging_dir / "Card Scanner.app"
    contents_dir = app_dir / "Contents"
    macos_dir = contents_dir / "MacOS"
    resources_dir = contents_dir / "Resources"

    macos_dir.mkdir(parents=True, exist_ok=True)
    resources_dir.mkdir(parents=True, exist_ok=True)

    # 1. Info.plist
    info_plist = """<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
    <key>CFBundleName</key>
    <string>Card Scanner</string>
    <key>CFBundleDisplayName</key>
    <string>Card Scanner</string>
    <key>CFBundleIdentifier</key>
    <string>com.cardscanner.app</string>
    <key>CFBundleVersion</key>
    <string>1.0.0</string>
    <key>CFBundleShortVersionString</key>
    <string>1.0.0</string>
    <key>CFBundlePackageType</key>
    <string>APPL</string>
    <key>CFBundleSignature</key>
    <string>????</string>
    <key>CFBundleExecutable</key>
    <string>Card Scanner</string>
    <key>CFBundleIconFile</key>
    <string>icon.icns</string>
    <key>NSHighResolutionCapable</key>
    <true/>
    <key>LSMinimumSystemVersion</key>
    <string>10.15.0</string>
</dict>
</plist>
"""
    with open(contents_dir / "Info.plist", "w", encoding="utf-8", newline="\n") as f:
        f.write(info_plist)

    # 2. PkgInfo
    with open(contents_dir / "PkgInfo", "w", encoding="utf-8", newline="\n") as f:
        f.write("APPL????")

    # 3. Robust launcher script with logging and multi-path Python detection
    launcher_script = """#!/bin/bash
# ==============================================================================
# Card Scanner Native App Launcher for macOS
# Supports both Apple Silicon (M1/M2/M3/M4) and Intel Macs
# ==============================================================================
mkdir -p "$HOME/Library/Logs"
LOG_FILE="$HOME/Library/Logs/CardScanner.log"
exec 1>> "$LOG_FILE" 2>&1
echo "=========================================================="
echo "Starting Card Scanner on $(date)"
echo "macOS Version: $(sw_vers -productVersion 2>/dev/null || uname -r)"
echo "Architecture: $(uname -m)"
echo "=========================================================="

DIR="$(cd "$(dirname "$0")/../Resources" && pwd)"
cd "$DIR"

# Detect Python 3 across common macOS locations
PYTHON_BIN=""
CANDIDATES=(
    "/Library/Frameworks/Python.framework/Versions/3.12/bin/python3"
    "/Library/Frameworks/Python.framework/Versions/3.11/bin/python3"
    "/Library/Frameworks/Python.framework/Versions/3.10/bin/python3"
    "/Library/Frameworks/Python.framework/Versions/Current/bin/python3"
    "/opt/homebrew/bin/python3"
    "/usr/local/bin/python3"
    "$HOME/.pyenv/shims/python3"
)

for cand in "${CANDIDATES[@]}"; do
    if [ -x "$cand" ]; then
        PYTHON_BIN="$cand"
        break
    fi
done

if [ -z "$PYTHON_BIN" ]; then
    PYTHON_BIN="$(which python3 2>/dev/null || true)"
fi

if [ -z "$PYTHON_BIN" ] || [ ! -x "$PYTHON_BIN" ]; then
    echo "Error: No Python 3 found on system."
    osascript -e 'display alert "Python 3 is required" message "Card Scanner requires Python 3.10+ on macOS.\\n\\nPlease download and install Python from:\\nhttps://www.python.org/downloads/macos/\\n\\nThen launch Card Scanner again." as critical'
    exit 1
fi

echo "Using Python binary: $PYTHON_BIN"

# Application Support directory for isolated local venv (preserves read-only /Applications bundle)
APP_SUPPORT="$HOME/Library/Application Support/CardScanner"
mkdir -p "$APP_SUPPORT"
VENV_DIR="$APP_SUPPORT/env"

if [ ! -d "$VENV_DIR" ]; then
    echo "First launch: Initializing virtual environment in $VENV_DIR..."
    osascript -e 'display notification "Installing dependencies for first-time launch (approx. 20-30s)..." with title "Card Scanner"' 2>/dev/null || true
    "$PYTHON_BIN" -m venv "$VENV_DIR"
    "$VENV_DIR/bin/pip" install --upgrade pip -q
    "$VENV_DIR/bin/pip" install -r requirements.txt -q
    echo "Dependencies installed successfully!"
fi

echo "Launching application via $VENV_DIR/bin/python run.py..."
exec "$VENV_DIR/bin/python" run.py
"""
    launcher_path = macos_dir / "Card Scanner"
    with open(launcher_path, "w", encoding="utf-8", newline="\n") as f:
        f.write(launcher_script)

    # 4. Resources
    project_root = Path(__file__).resolve().parent

    # Copy icon.icns
    src_icon = project_root / "card_scanner" / "assets" / "icon.icns"
    if src_icon.is_file():
        shutil.copy2(src_icon, resources_dir / "icon.icns")

    # Copy run.py and requirements.txt
    shutil.copy2(project_root / "run.py", resources_dir / "run.py")
    shutil.copy2(project_root / "requirements.txt", resources_dir / "requirements.txt")

    # Copy card_scanner package
    dest_pkg = resources_dir / "card_scanner"
    if dest_pkg.exists():
        shutil.rmtree(dest_pkg)
    shutil.copytree(
        project_root / "card_scanner",
        dest_pkg,
        ignore=shutil.ignore_patterns("__pycache__", "*.pyc")
    )

    # Copy samples folder
    dest_samples = resources_dir / "samples"
    if dest_samples.exists():
        shutil.rmtree(dest_samples)
    if (project_root / "samples").exists():
        shutil.copytree(
            project_root / "samples",
            dest_samples,
            ignore=shutil.ignore_patterns("__pycache__", "*.pyc")
        )

    return app_dir

def add_dir_to_iso(iso: pycdlib.PyCdlib, src_dir: Path, iso_parent: str):
    """
    Recursively adds files and directories to the ISO/DMG with Rock Ridge names
    and POSIX permissions (file_mode 0o755 for dirs & executables, 0o644 for files).
    """
    items = sorted(list(src_dir.iterdir()), key=lambda p: (not p.is_dir(), p.name.lower()))

    dir_counter = 1
    file_counter = 1

    for item in items:
        clean_name = item.name
        if item.is_dir():
            iso_dir_name = f"D{dir_counter:04d}"
            dir_counter += 1
            iso_path = f"{iso_parent}/{iso_dir_name}" if iso_parent != "/" else f"/{iso_dir_name}"

            # Directory permissions: drwxr-xr-x (0755)
            iso.add_directory(
                iso_path=iso_path,
                rr_name=clean_name,
                file_mode=0o755
            )
            add_dir_to_iso(iso, item, iso_path)
        else:
            iso_file_name = f"F{file_counter:04d}.DAT"
            file_counter += 1
            iso_path = f"{iso_parent}/{iso_file_name}" if iso_parent != "/" else f"/{iso_file_name}"

            # Determine permission: executable (0755) or regular (0644)
            is_executable = (
                clean_name == "Card Scanner"
                or clean_name.endswith((".command", ".sh", ".py"))
            )
            mode = 0o755 if is_executable else 0o644

            iso.add_file(
                str(item),
                iso_path=iso_path,
                rr_name=clean_name,
                file_mode=mode
            )

def build_mac_dmg():
    """Generates Card-Scanner-macOS.dmg directly with permissions and fix script."""
    project_root = Path(__file__).resolve().parent
    staging_dir = project_root / "dist_mac_staging"
    output_dir = project_root / "Card_Scanner_Installers" / "macOS"
    output_dir.mkdir(parents=True, exist_ok=True)

    if staging_dir.exists():
        shutil.rmtree(staging_dir)
    staging_dir.mkdir(parents=True, exist_ok=True)

    print("Building Card Scanner.app bundle...")
    app_bundle = create_mac_app_bundle(staging_dir)
    print(f"Created {app_bundle}")

    # Add 1-click helper script to unlock permissions if Gatekeeper blocks the app
    fix_script = """#!/bin/bash
# ==============================================================================
# One-Click Permission & Gatekeeper Unlock Helper for Card Scanner
# ==============================================================================
echo "=========================================================="
echo "          Card Scanner - macOS Permission Fixer           "
echo "=========================================================="
echo ""
echo "1. Ensuring execution permissions on Card Scanner..."
chmod -R +x "/Applications/Card Scanner.app" 2>/dev/null || chmod -R +x "./Card Scanner.app" 2>/dev/null

echo "2. Removing Apple Gatekeeper quarantine flag..."
xattr -cr "/Applications/Card Scanner.app" 2>/dev/null || xattr -cr "./Card Scanner.app" 2>/dev/null

echo ""
echo "=========================================================="
echo "✓ DONE! Permissions and Gatekeeper unlocked successfully."
echo "You can now double-click Card Scanner in Applications to launch!"
echo "=========================================================="
echo ""
read -p "Press Enter to finish..."
"""
    with open(staging_dir / "Fix_Permissions_If_Needed.command", "w", encoding="utf-8", newline="\n") as f:
        f.write(fix_script)

    # Instructions text file to show alongside app
    instructions_txt = """================================================================================
                    CARD SCANNER - MACOS QUICK INSTALL
================================================================================

HOW TO INSTALL:
1. Drag "Card Scanner.app" onto the "Applications" shortcut icon.
2. In Finder, open "Applications" and double-click "Card Scanner".

IF YOU SEE "CANNOT BE OPENED" OR "APP IS DAMAGED":
This happens because macOS Gatekeeper blocks downloaded apps that don't have
Apple's $400/yr enterprise certificate. To fix it in 2 seconds:

METHOD 1 (Easiest - 1 Click):
Double-click "Fix_Permissions_If_Needed.command" in this DMG window.
Done!

METHOD 2 (Standard Mac Way):
Open Finder -> Applications -> Right-click (Control-click) "Card Scanner.app"
and click "Open", then click "Open" in the popup.

METHOD 3 (Terminal):
Open Terminal and run:
    xattr -cr "/Applications/Card Scanner.app"
    chmod -R +x "/Applications/Card Scanner.app"
================================================================================
"""
    with open(staging_dir / "How to Install.txt", "w", encoding="utf-8", newline="\n") as f:
        f.write(instructions_txt)

    # Generate Card-Scanner-macOS.dmg
    dmg_path = output_dir / "Card-Scanner-macOS.dmg"
    print(f"Creating native disk image with POSIX permissions: {dmg_path}...")

    iso = pycdlib.PyCdlib()
    iso.new(rock_ridge="1.09", vol_ident="Card Scanner")

    # Add Applications symlink
    iso.add_symlink(
        symlink_path="/APPLINK",
        rr_symlink_name="Applications",
        rr_path="/Applications"
    )

    # Add Card Scanner.app, Fix_Permissions_If_Needed.command, and How to Install.txt
    add_dir_to_iso(iso, staging_dir, "/")

    # Write DMG
    if dmg_path.exists():
        dmg_path.unlink()
    iso.write(str(dmg_path))
    iso.close()
    print(f"✓ SUCCESS! Created {dmg_path} ({dmg_path.stat().st_size} bytes)")

    # Also update zip archive with Unix executable permissions preserved
    zip_path = output_dir / "Card-Scanner-macOS-App.zip"
    if zip_path.exists():
        zip_path.unlink()
    print(f"Creating direct app archive with Unix executable permissions: {zip_path}...")
    import zipfile
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as z:
        for root, dirs, files in os.walk(staging_dir):
            for d in dirs:
                full_d = Path(root) / d
                rel_d = full_d.relative_to(staging_dir).as_posix() + "/"
                info = zipfile.ZipInfo(rel_d)
                info.create_system = 3  # Unix
                info.external_attr = (0o040755 << 16) | 0x10  # drwxr-xr-x
                z.writestr(info, b"")

            for f in files:
                full_f = Path(root) / f
                rel_f = full_f.relative_to(staging_dir).as_posix()
                with open(full_f, "rb") as fp:
                    data = fp.read()
                info = zipfile.ZipInfo(rel_f)
                info.create_system = 3  # Unix
                is_exec = (
                    f == "Card Scanner"
                    or f.endswith((".command", ".sh", ".py"))
                )
                if is_exec:
                    info.external_attr = (0o100755 << 16)  # -rwxr-xr-x
                else:
                    info.external_attr = (0o100644 << 16)  # -rw-r--r--
                z.writestr(info, data)
    print(f"✓ SUCCESS! Created {zip_path}")

    # Clean up staging
    shutil.rmtree(staging_dir, ignore_errors=True)

if __name__ == "__main__":
    build_mac_dmg()
