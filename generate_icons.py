"""
Script to generate multi-resolution app icons (.ico, .png, and .icns) for Card Scanner.
"""

import os
from PIL import Image, ImageDraw, ImageFont

def create_base_icon(size=512) -> Image.Image:
    """Draws a clean, modern icon for Card Scanner."""
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)

    # Outer rounded square background (deep modern slate-blue gradient/color)
    bg_color = (30, 41, 59, 255)  # Tailwind slate-800
    accent_blue = (37, 99, 235, 255) # Blue-600
    card_bg = (255, 255, 255, 255)

    # Draw rounded rectangle background
    padding = size // 16
    draw.rounded_rectangle(
        [(padding, padding), (size - padding, size - padding)],
        radius=size // 6,
        fill=bg_color
    )

    # Draw tilted or centered business card
    c_left = size // 5
    c_top = size // 4
    c_right = size - (size // 5)
    c_bottom = size - (size // 4)

    # Card shadow
    draw.rounded_rectangle(
        [(c_left + 8, c_top + 10), (c_right + 8, c_bottom + 10)],
        radius=size // 24,
        fill=(15, 23, 42, 140)
    )

    # Card body
    draw.rounded_rectangle(
        [(c_left, c_top), (c_right, c_bottom)],
        radius=size // 24,
        fill=card_bg
    )

    # Card top color bar
    bar_height = size // 16
    draw.rounded_rectangle(
        [(c_left, c_top), (c_right, c_top + bar_height)],
        radius=size // 24,
        fill=accent_blue
    )
    # Fix rounded bottom corners of top bar
    draw.rectangle(
        [(c_left, c_top + bar_height // 2), (c_right, c_top + bar_height)],
        fill=accent_blue
    )

    # Contact silhouette / chip on left
    chip_left = c_left + size // 16
    chip_top = c_top + size // 10
    chip_size = size // 10
    draw.ellipse(
        [(chip_left, chip_top), (chip_left + chip_size, chip_top + chip_size)],
        fill=(148, 163, 184, 255)
    )

    # Text lines on card
    line_x = chip_left + chip_size + size // 24
    line_w = (c_right - size // 16) - line_x

    # Name bar
    draw.rounded_rectangle(
        [(line_x, chip_top + 4), (line_x + line_w * 0.7, chip_top + size // 32)],
        radius=4,
        fill=(30, 41, 59, 255)
    )
    # Role bar
    draw.rounded_rectangle(
        [(line_x, chip_top + size // 18), (line_x + line_w * 0.5, chip_top + size // 18 + size // 40)],
        radius=3,
        fill=(100, 116, 139, 255)
    )

    # Bottom detail lines (phone, email, web)
    detail_y = c_top + size // 4.5
    for i in range(3):
        y = detail_y + i * (size // 24)
        draw.rounded_rectangle(
            [(chip_left, y), (chip_left + (c_right - chip_left - size // 16) * (0.8 - i * 0.15), y + size // 48)],
            radius=3,
            fill=(203, 213, 225, 255)
        )

    # Optical scanner beam across card (emerald green or cyan laser line)
    laser_y = size // 2
    laser_color = (16, 185, 129, 220) # Emerald-500
    draw.line(
        [(c_left - 10, laser_y), (c_right + 10, laser_y)],
        fill=laser_color,
        width=max(3, size // 120)
    )

    # Scanner lens indicator
    draw.ellipse(
        [(size // 2 - size // 20, laser_y - size // 20), (size // 2 + size // 20, laser_y + size // 20)],
        outline=(16, 185, 129, 255),
        width=max(2, size // 160)
    )

    return img

def main():
    assets_dir = os.path.join("card_scanner", "assets")
    os.makedirs(assets_dir, exist_ok=True)

    base = create_base_icon(512)

    # Save PNG
    png_path = os.path.join(assets_dir, "icon.png")
    base.save(png_path, "PNG")
    print(f"Generated {png_path}")

    # Save Windows ICO (multi-res: 16, 32, 48, 64, 128, 256)
    ico_path = os.path.join(assets_dir, "icon.ico")
    icon_sizes = [(16, 16), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)]
    base.save(ico_path, format="ICO", sizes=icon_sizes)
    print(f"Generated {ico_path}")

    # Save macOS ICNS (or high-res PNG for icns creation)
    # Pillow supports saving ICNS on platforms with support, or we save icon.icns format
    icns_path = os.path.join(assets_dir, "icon.icns")
    try:
        base.save(icns_path, format="ICNS")
        print(f"Generated {icns_path}")
    except Exception as ex:
        print(f"Direct ICNS export fallback ({ex}); saved high-res icon.png for macOS packaging.")

if __name__ == "__main__":
    main()
