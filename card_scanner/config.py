"""
Configuration, constants, and keyword dictionaries for Card Scanner.
"""

APP_NAME = "Card Scanner"
APP_VERSION = "1.0.0"
DEFAULT_EXCEL_FILENAME = "business_cards.xlsx"

SUPPORTED_IMAGE_EXTENSIONS = (".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".webp")

# Target scale for OCR image preprocessing
OCR_TARGET_MAX_DIM = 2000

# Excel columns configuration: (Column Title, Column Width)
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
    "managing director", "executive director", "creative director", "art director",
    "director", "founder & ceo", "ceo & founder", "co-founder", "cofounder", "founder",
    "chief executive officer", "ceo", "chief technology officer", "cto",
    "chief financial officer", "cfo", "chief operating officer", "coo",
    "chief marketing officer", "cmo", "president", "vice president", "vp",
    "general manager", "gm", "assistant manager", "project manager", "product manager",
    "senior manager", "manager", "senior partner", "partner", "proprietor", "owner",
    "principal", "head of", "head", "team lead", "lead developer", "lead",
    "senior developer", "software developer", "web developer", "full stack developer",
    "developer", "programmer", "software engineer", "engineer", "architect",
    "graphic designer", "ui/ux designer", "ux designer", "ui designer", "web designer",
    "product designer", "interior designer", "fashion designer", "designer",
    "illustrator", "photographer", "videographer", "video editor", "editor",
    "senior consultant", "consultant", "senior advisor", "advisor",
    "specialist", "business analyst", "analyst", "officer", "associate",
    "sales executive", "marketing executive", "executive", "coordinator",
    "administrator", "representative", "agent", "advocate", "chartered accountant",
    "accountant", "auditor", "lawyer", "attorney", "ca", "doctor", "physician",
    "surgeon", "professor", "lecturer", "trainer", "instructor", "freelancer"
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
    "st", "st.", "avenue", "ave", "ave.", "boulevard", "blvd", "suite",
    "ste", "lane", "gali", "marg", "bazaar", "bazar", "mandi",
    "industrial area", "ind. area", "riico", "midc", "gidc", "sidco", "sez",
    "opp", "opp.", "opposite", "near", "nr.", "behind", "beside",
    "next to", "above", "landmark", "jaipur", "delhi", "new delhi", "mumbai",
    "bengaluru", "bangalore", "hyderabad", "chennai", "kolkata", "pune",
    "ahmedabad", "gurgaon", "gurugram", "noida", "ghaziabad", "faridabad",
    "chandigarh", "lucknow", "kanpur", "indore", "bhopal", "surat", "vadodara",
    "nagpur", "patna", "ranchi", "rajasthan", "maharashtra", "gujarat",
    "karnataka", "tamil nadu", "uttar pradesh", "haryana", "punjab", "india",
    "pin", "pin:", "pincode", "zip", "zipcode", "zip code", "postal"
]
