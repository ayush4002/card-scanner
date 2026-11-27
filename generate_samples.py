"""
Helper script to generate realistic sample business cards (single-sided and two-sided)
for testing the Business Card Scanner application.
"""

import os
from PIL import Image, ImageDraw, ImageFont

def generate_sample_cards():
    os.makedirs("samples/batch", exist_ok=True)

    try:
        font_title = ImageFont.truetype("arial.ttf", 26)
        font_bold = ImageFont.truetype("arialbd.ttf", 24)
        font_sub = ImageFont.truetype("arial.ttf", 18)
        font_regular = ImageFont.truetype("arial.ttf", 16)
    except Exception:
        font_title = font_bold = font_sub = font_regular = None

    # --------------------------------------------------------------------------
    # Card 1: 2-Sided Tech Company Card
    # --------------------------------------------------------------------------
    # Front
    f1 = Image.new("RGB", (1050, 600), color=(255, 255, 255))
    d1 = ImageDraw.Draw(f1)
    d1.rectangle([(0, 0), (1050, 90)], fill=(30, 41, 59))
    d1.text((50, 30), "HORIZON INFOTECH PVT. LTD.", font=font_title, fill=(255, 255, 255))

    d1.text((60, 140), "Vikram Singhania", font=font_bold, fill=(15, 23, 42))
    d1.text((60, 185), "Chief Executive Officer & Founder", font=font_sub, fill=(71, 85, 105))

    d1.text((60, 260), "Phone: +91 98291 55443, +91 141 4059000", font=font_regular, fill=(51, 65, 85))
    d1.text((60, 305), "Email: vikram@horizoninfo.com", font=font_regular, fill=(51, 65, 85))
    d1.text((60, 350), "Website: www.horizoninfo.com", font=font_regular, fill=(51, 65, 85))
    f1.save("samples/card1_front.png")
    f1.save("samples/batch/card1_front.png")

    # Back
    b1 = Image.new("RGB", (1050, 600), color=(248, 250, 252))
    db1 = ImageDraw.Draw(b1)
    db1.rectangle([(0, 0), (1050, 75)], fill=(71, 85, 105))
    db1.text((50, 24), "REGISTERED OFFICE", font=font_title, fill=(255, 255, 255))

    db1.text((60, 140), "Plot No. B-12, IT Park, EPIP Zone,", font=font_regular, fill=(30, 41, 59))
    db1.text((60, 185), "Sitapura Industrial Area, Tonk Road,", font=font_regular, fill=(30, 41, 59))
    db1.text((60, 230), "Jaipur - 302022, Rajasthan, India", font=font_regular, fill=(30, 41, 59))
    db1.text((60, 320), "Branches: New Delhi | Bengaluru | Mumbai", font=font_sub, fill=(71, 85, 105))
    b1.save("samples/card1_back.png")
    b1.save("samples/batch/card1_back.png")

    # --------------------------------------------------------------------------
    # Card 2: 1-Sided Management Consultancy Card
    # --------------------------------------------------------------------------
    f2 = Image.new("RGB", (1050, 600), color=(255, 255, 255))
    d2 = ImageDraw.Draw(f2)
    d2.rectangle([(0, 0), (25, 600)], fill=(15, 118, 110))
    d2.text((60, 45), "VANGUARD MANAGEMENT CONSULTANCY LLP", font=font_title, fill=(15, 118, 110))

    d2.text((60, 135), "Dr. Priya Sharma", font=font_bold, fill=(15, 23, 42))
    d2.text((60, 180), "Senior Partner & Principal Advisor", font=font_sub, fill=(100, 116, 139))

    d2.text((60, 255), "Mobile: +91 99887 76655", font=font_regular, fill=(30, 41, 59))
    d2.text((60, 300), "Email: priya.sharma@vanguardconsult.in", font=font_regular, fill=(30, 41, 59))
    d2.text((60, 345), "Website: www.vanguardconsult.in", font=font_regular, fill=(30, 41, 59))

    d2.text((60, 420), "Office 405, 4th Floor, World Trade Tower,", font=font_regular, fill=(51, 65, 85))
    d2.text((60, 465), "Barakhamba Road, Connaught Place, New Delhi - 110001", font=font_regular, fill=(51, 65, 85))
    f2.save("samples/card2_front.png")
    f2.save("samples/batch/card2_front.png")

    # --------------------------------------------------------------------------
    # Card 3: 2-Sided Industrial & Trading Card
    # --------------------------------------------------------------------------
    f3 = Image.new("RGB", (1050, 600), color=(255, 255, 255))
    d3 = ImageDraw.Draw(f3)
    d3.rectangle([(0, 0), (1050, 90)], fill=(185, 28, 28))
    d3.text((50, 28), "SHARMA INDUSTRIES & TRADING CO.", font=font_title, fill=(255, 255, 255))

    d3.text((60, 140), "Rajesh Kumar Sharma", font=font_bold, fill=(15, 23, 42))
    d3.text((60, 185), "Managing Director", font=font_sub, fill=(71, 85, 105))

    d3.text((60, 260), "Phone: +91 98290 11223, 0141 2345678", font=font_regular, fill=(51, 65, 85))
    d3.text((60, 305), "Email: rksharma@sharmatrading.co.in", font=font_regular, fill=(51, 65, 85))
    d3.text((60, 350), "Website: www.sharmatrading.co.in", font=font_regular, fill=(51, 65, 85))
    f3.save("samples/card3_front.png")
    f3.save("samples/batch/card3_front.png")

    b3 = Image.new("RGB", (1050, 600), color=(250, 250, 250))
    db3 = ImageDraw.Draw(b3)
    db3.rectangle([(0, 0), (1050, 75)], fill=(185, 28, 28))
    db3.text((50, 24), "FACTORY & REGISTERED OFFICE", font=font_title, fill=(255, 255, 255))
    db3.text((60, 140), "Plot No. 85-86, RIICO Industrial Area, Phase 2,", font=font_regular, fill=(30, 41, 59))
    db3.text((60, 185), "Near Transport Nagar, Jaipur - 302004, Rajasthan", font=font_regular, fill=(30, 41, 59))
    b3.save("samples/card3_back.png")
    b3.save("samples/batch/card3_back.png")

    print(f"Sample business cards successfully created in: {os.path.abspath('samples')}")

if __name__ == "__main__":
    generate_sample_cards()
