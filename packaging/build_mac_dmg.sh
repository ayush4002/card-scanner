#!/usr/bin/env bash
# ==============================================================================
# Build script for macOS: Produces Card Scanner.app and a Drag-and-Drop .dmg
# Supports Intel (x86_64) and Apple Silicon (arm64 / M1 / M2 / M3 / M4)
# ==============================================================================
set -e

echo "=== 1. Checking Python and Build Tools ==="
python3 --version
pip install -r requirements.txt

echo "=== 2. Building Card Scanner.app with PyInstaller ==="
pyinstaller --clean -y packaging/card_scanner.spec

APP_PATH="dist/Card Scanner.app"

if [ ! -d "$APP_PATH" ]; then
    echo "Error: $APP_PATH was not created!"
    exit 1
fi

echo "=== 3. Ad-hoc Codesigning App Bundle ==="
# Ad-hoc sign so Gatekeeper allows right-click 'Open' on macOS Catalina, Big Sur, Monterey, Ventura, Sonoma & Sequoia
codesign --force --deep --sign - "$APP_PATH"

echo "=== 4. Creating Drag-and-Drop .dmg ==="
DMG_PATH="dist/Card-Scanner-macOS.dmg"
rm -f "$DMG_PATH"

if command -v create-dmg &> /dev/null; then
    echo "Using create-dmg utility..."
    create-dmg \
      --volname "Card Scanner" \
      --volicon "card_scanner/assets/icon.icns" \
      --window-pos 200 120 \
      --window-size 600 400 \
      --icon-size 100 \
      --icon "Card Scanner.app" 175 120 \
      --hide-extension "Card Scanner.app" \
      --app-drop-link 425 120 \
      "$DMG_PATH" \
      "$APP_PATH"
else
    echo "create-dmg not found; using native macOS hdiutil fallback..."
    STAGING_DIR="dist/dmg_staging"
    rm -rf "$STAGING_DIR"
    mkdir -p "$STAGING_DIR"

    # Copy app bundle
    cp -R "$APP_PATH" "$STAGING_DIR/"
    # Create Applications shortcut link
    ln -s /Applications "$STAGING_DIR/Applications"

    # Create compressed DMG
    hdiutil create \
      -volname "Card Scanner" \
      -srcfolder "$STAGING_DIR" \
      -ov \
      -format UDZO \
      "$DMG_PATH"

    rm -rf "$STAGING_DIR"
fi

echo "=========================================================="
echo "✓ SUCCESS! macOS DMG created at: $DMG_PATH"
echo "=========================================================="
