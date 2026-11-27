"""
Export helpers for CSV and RFC 2426 vCard (.vcf) formats.
"""

import csv
import datetime
from .config import EXCEL_COLUMNS

class ExportManager:
    """Handles exporting cards to vCard and CSV."""

    @staticmethod
    def generate_vcard(data: dict) -> str:
        """Generates standard vCard 3.0 text for a single contact."""
        name = data.get("name", "").strip() or "Business Contact"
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

        vcard_lines.append(f"NOTE:Scanned via Card Scanner on {data.get('scanned_on', datetime.datetime.now().strftime('%Y-%m-%d'))}")
        vcard_lines.append("END:VCARD")
        return "\n".join(vcard_lines) + "\n"

    @staticmethod
    def export_vcard_file(data: dict, output_file: str):
        """Exports a single card to a .vcf file."""
        content = ExportManager.generate_vcard(data)
        with open(output_file, "w", encoding="utf-8") as f:
            f.write(content)

    @staticmethod
    def export_csv_file(cards_data: list[dict], output_file: str):
        """Exports a list of card dictionaries to a CSV file."""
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
