"""
Generate diverse synthetic business card images for testing extraction accuracy.
Creates cards with varied layouts, fonts, phone formats, and international styles.
"""
import os
from PIL import Image, ImageDraw, ImageFont

OUT_DIR = "test_cards"
os.makedirs(OUT_DIR, exist_ok=True)

def load_font(size, bold=False):
    candidates = [
        "arialbd.ttf" if bold else "arial.ttf",
        "C:/Windows/Fonts/arialbd.ttf" if bold else "C:/Windows/Fonts/arial.ttf",
        "C:/Windows/Fonts/calibrib.ttf" if bold else "C:/Windows/Fonts/calibri.ttf",
        "C:/Windows/Fonts/timesbd.ttf" if bold else "C:/Windows/Fonts/times.ttf",
    ]
    for c in candidates:
        if os.path.exists(c):
            try:
                return ImageFont.truetype(c, size)
            except Exception:
                pass
    return ImageFont.load_default()

def draw_text(d, pos, text, font, fill=(0,0,0)):
    d.text(pos, text, font=font, fill=fill)

def card_w(canvas, text, font):
    return canvas.textlength(text, font=font)

# ---------------------------------------------------------------
# Card A: Classic Indian tech card (centered, two phone numbers)
# ---------------------------------------------------------------
def make_card_a():
    img = Image.new("RGB", (1050, 600), (255,255,255))
    d = ImageDraw.Draw(img)
    f_title = load_font(28, True)
    f_bold = load_font(24, True)
    f_sub = load_font(18)
    f_reg = load_font(16)
    # Header band
    d.rectangle([(0,0),(1050,90)], fill=(30,41,59))
    draw_text(d, (50,28), "TECHSOLVE INDIA PVT. LTD.", f_title, (255,255,255))
    # Body
    draw_text(d, (60,140), "Aisha Rahman", f_bold, (15,23,42))
    draw_text(d, (60,185), "Senior Software Architect", f_sub, (71,85,105))
    draw_text(d, (60,255), "Mobile: +91 98765 43210", f_reg, (51,65,85))
    draw_text(d, (60,300), "Office: 011 2345 6789", f_reg, (51,65,85))
    draw_text(d, (60,345), "Email: aisha.rahman@techsolve.in", f_reg, (51,65,85))
    draw_text(d, (60,390), "Website: www.techsolveindia.com", f_reg, (51,65,85))
    draw_text(d, (60,450), "405, Cyber Tower, MG Road, Bengaluru - 560001", f_reg, (51,65,85))
    img.save(f"{OUT_DIR}/cardA_indian_tech.png")

# ---------------------------------------------------------------
# Card B: US-style card with title prefix, initials, LLC
# ---------------------------------------------------------------
def make_card_b():
    img = Image.new("RGB", (1050, 600), (255,255,255))
    d = ImageDraw.Draw(img)
    f_title = load_font(26, True)
    f_bold = load_font(24, True)
    f_sub = load_font(18)
    f_reg = load_font(16)
    d.rectangle([(0,0),(120,600)], fill=(15,118,110))
    draw_text(d, (150,40), "MERIDIAN PARTNERS LLC", f_title, (15,118,110))
    draw_text(d, (150,130), "Dr. J. K. Sharma", f_bold, (15,23,42))
    draw_text(d, (150,175), "Managing Director & Principal Advisor", f_sub, (100,116,139))
    draw_text(d, (150,245), "Mobile: +1 (415) 555-0123", f_reg, (51,65,85))
    draw_text(d, (150,290), "Email: jk.sharma@meridianpartners.us", f_reg, (51,65,85))
    draw_text(d, (150,335), "Web: https://meridianpartners.us", f_reg, (51,65,85))
    draw_text(d, (150,395), "Suite 1200, 450 Market Street, San Francisco, CA 94105", f_reg, (51,65,85))
    img.save(f"{OUT_DIR}/cardB_us_llc.png")

# ---------------------------------------------------------------
# Card C: Minimalist card, single phone, no website
# ---------------------------------------------------------------
def make_card_c():
    img = Image.new("RGB", (1050, 600), (250,250,250))
    d = ImageDraw.Draw(img)
    f_title = load_font(24, True)
    f_bold = load_font(22, True)
    f_reg = load_font(16)
    draw_text(d, (60,100), "SRI SAI TRADERS", f_title, (185,28,28))
    draw_text(d, (60,170), "Ramesh Gupta", f_bold, (15,23,42))
    draw_text(d, (60,210), "Proprietor", f_reg, (71,85,105))
    draw_text(d, (60,260), "Ph: 9829011223", f_reg, (51,65,85))
    draw_text(d, (60,300), "Email: ramesh@sris_traders.com", f_reg, (51,65,85))
    draw_text(d, (60,340), "Shop No. 5, Nehru Bazaar, Jaipur - 302003", f_reg, (51,65,85))
    img.save(f"{OUT_DIR}/cardC_minimalist.png")

# ---------------------------------------------------------------
# Card D: Two-sided card - front has contact, back has address only
# ---------------------------------------------------------------
def make_card_d_front():
    img = Image.new("RGB", (1050, 600), (255,255,255))
    d = ImageDraw.Draw(img)
    f_title = load_font(26, True)
    f_bold = load_font(24, True)
    f_sub = load_font(18)
    f_reg = load_font(16)
    d.rectangle([(0,0),(1050,80)], fill=(71,85,105))
    draw_text(d, (50,20), "GLOBAL LOGISTICS LLP", f_title, (255,255,255))
    draw_text(d, (60,130), "Ms. Fatima Ali", f_bold, (15,23,42))
    draw_text(d, (60,175), "Operations Head", f_sub, (100,116,139))
    draw_text(d, (60,230), "M: +91 99887 76655", f_reg, (51,65,85))
    draw_text(d, (60,275), "E: fatima.ali@globallogistics.co.in", f_reg, (51,65,85))
    draw_text(d, (60,320), "W: www.globallogistics.in", f_reg, (51,65,85))
    img.save(f"{OUT_DIR}/cardD_front.png")

def make_card_d_back():
    img = Image.new("RGB", (1050, 600), (248,250,252))
    d = ImageDraw.Draw(img)
    f_reg = load_font(16)
    d.rectangle([(0,0),(1050,70)], fill=(71,85,105))
    draw_text(d, (50,20), "REGISTERED OFFICE", load_font(24, True), (255,255,255))
    draw_text(d, (60,130), "Plot No. 85-86, RIICO Industrial Area, Phase 2", f_reg, (30,41,59))
    draw_text(d, (60,175), "Near Transport Nagar, Jaipur - 302004, Rajasthan", f_reg, (30,41,59))
    img.save(f"{OUT_DIR}/cardD_back.png")

# ---------------------------------------------------------------
# Card E: International UK card with landline
# ---------------------------------------------------------------
def make_card_e():
    img = Image.new("RGB", (1050, 600), (255,255,255))
    d = ImageDraw.Draw(img)
    f_title = load_font(24, True)
    f_bold = load_font(22, True)
    f_sub = load_font(18)
    f_reg = load_font(16)
    draw_text(d, (60,80), "LONDON CONSULTING LTD", f_title, (30,41,59))
    draw_text(d, (60,150), "Mr. Oliver Thompson", f_bold, (15,23,42))
    draw_text(d, (60,190), "Chief Financial Officer", f_sub, (71,85,105))
    draw_text(d, (60,240), "Tel: +44 20 7946 0123", f_reg, (51,65,85))
    draw_text(d, (60,280), "Mob: +44 7700 900123", f_reg, (51,65,85))
    draw_text(d, (60,320), "Email: o.thompson@londonconsulting.co.uk", f_reg, (51,65,85))
    draw_text(d, (60,360), "Web: londonconsulting.co.uk", f_reg, (51,65,85))
    draw_text(d, (60,410), "22 Baker Street, London, W1U 8BW, United Kingdom", f_reg, (51,65,85))
    img.save(f"{OUT_DIR}/cardE_uk.png")

# ---------------------------------------------------------------
# Card F: Bad OCR simulation - small text, low contrast (challenge case)
# ---------------------------------------------------------------
def make_card_f():
    img = Image.new("RGB", (1050, 600), (240,240,240))
    d = ImageDraw.Draw(img)
    f_small = load_font(14)
    f_tiny = load_font(12)
    draw_text(d, (60,100), "TINY TEXT SOLUTIONS", f_small, (120,120,120))
    draw_text(d, (60,140), "Name: Z. Xiao", f_small, (80,80,80))
    draw_text(d, (60,170), "Role: Founder", f_small, (80,80,80))
    draw_text(d, (60,200), "Phone: +86 10 1234 5678", f_small, (80,80,80))
    draw_text(d, (60,230), "Email: z.xiao@tinytext.cn", f_small, (80,80,80))
    img.save(f"{OUT_DIR}/cardF_small_text.png")

# ---------------------------------------------------------------
# Card G: Name with hyphen and multiple words
# ---------------------------------------------------------------
def make_card_g():
    img = Image.new("RGB", (1050, 600), (255,255,255))
    d = ImageDraw.Draw(img)
    f_title = load_font(24, True)
    f_bold = load_font(22, True)
    f_sub = load_font(18)
    f_reg = load_font(16)
    draw_text(d, (60,80), "DELHI HEALTHCARE PVT. LTD.", f_title, (15,118,110))
    draw_text(d, (60,150), "Dr. Anjali Verma-Malhotra", f_bold, (15,23,42))
    draw_text(d, (60,195), "Senior Consultant, Cardiology", f_sub, (100,116,139))
    draw_text(d, (60,250), "Mobile: +91 99999 88888", f_reg, (51,65,85))
    draw_text(d, (60,290), "Email: anjali.vm@delhihealthcare.in", f_reg, (51,65,85))
    draw_text(d, (60,330), "Website: www.delhihealthcare.in", f_reg, (51,65,85))
    draw_text(d, (60,380), "A-12, Safdarjung Enclave, New Delhi - 110029", f_reg, (51,65,85))
    img.save(f"{OUT_DIR}/cardG_hyphenated_name.png")

# Generate all
make_card_a()
make_card_b()
make_card_c()
make_card_d_front()
make_card_d_back()
make_card_e()
make_card_f()
make_card_g()

print(f"Generated {len(os.listdir(OUT_DIR))} test cards in {OUT_DIR}/")
for f in sorted(os.listdir(OUT_DIR)):
    print(f"  {f}")
