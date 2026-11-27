"""
Position-aware heuristic parser for business cards.

Improvements over the previous line-only version:
* Uses OCR detection coordinates (top-to-bottom position) and confidence scores
  from RapidOCR so names near the top of the card are found first.
* Filters out low-confidence OCR garbage before parsing.
* Name extraction is less restrictive: allows titles (Dr., Mr., Ms.), initials
  (J. K. Sharma), and hyphenated names.
* Phone extraction is more permissive and strips common OCR noise.
"""
import re
from .config import DESIGNATION_KEYWORDS, COMPANY_KEYWORDS, ADDRESS_KEYWORDS


class CardParser:
    """Extracts structured contact details from raw OCR text lines."""

    # Drop OCR detections below this confidence (RapidOCR returns 0.0 - 1.0).
    MIN_CONFIDENCE = 0.30

    @staticmethod
    def clean_lines(raw_text: str) -> list[str]:
        """Cleans and splits raw text into normalized lines."""
        lines = []
        for line in raw_text.splitlines():
            # Skip divider markers inserted between front/back sides
            if line.startswith("--- ") and line.endswith(" ---"):
                continue
            cleaned = re.sub(r"\s+", " ", line).strip()
            if cleaned:
                lines.append(cleaned)
        return lines

    @staticmethod
    def _filter_detections(detections: list[dict]) -> list[dict]:
        """Keep only high-confidence detections, sorted top-to-bottom then left-to-right."""
        good = [d for d in detections if d.get("score", 0) >= CardParser.MIN_CONFIDENCE]
        # Band rows by 30px so text on the same visual line groups together
        good.sort(key=lambda d: (d["y"] // 30, d["x"]))
        return good

    # ------------------------------------------------------------------
    # Field extractors
    # ------------------------------------------------------------------

    @staticmethod
    def extract_emails(lines: list[str]) -> list[str]:
        """Extracts valid email addresses from text lines."""
        emails = []
        email_re = re.compile(r"\b[A-Za-z0-9._%+-]+@[A-Za-z0-9_.-]+\.[A-Za-z]{2,}\b")
        for line in lines:
            # 1. Direct regex match
            for match in email_re.findall(line):
                cleaned = match.strip(".,;:()<>[]\"' ")
                if cleaned and cleaned not in emails:
                    emails.append(cleaned)

            # 2. Labeled email fallback (e.g. 'Email: user@domain.com')
            label_match = re.search(
                r"\b(?:Email|E-mail|Mail|Emait)\s*[:\-]\s*([A-Za-z0-9._%+-]+@[A-Za-z0-9_.-]+)",
                line,
                re.IGNORECASE,
            )
            if label_match:
                cand = label_match.group(1).strip(".,;:()<>[]\"' ")
                # Fix missing dot before common TLDs (e.g. 'user@domainin' -> 'user@domain.in')
                m_tld = re.match(
                    r"^([A-Za-z0-9._%+-]+)@([A-Za-z0-9-]+?)(com|in|org|net|co)$",
                    cand,
                    re.IGNORECASE,
                )
                if m_tld and "." not in m_tld.group(2):
                    cand = f"{m_tld.group(1)}@{m_tld.group(2)}.{m_tld.group(3)}"
                if re.search(r"\.[A-Za-z]{2,}$", cand) and cand not in emails:
                    emails.append(cand)
        return emails

    @staticmethod
    def extract_websites(lines: list[str], found_emails: list[str]) -> list[str]:
        """Extracts website URLs and standalone domains, ignoring email domains."""
        websites = []
        web_re = re.compile(
            r"(?i)\b(?:https?:\/\/|www\.)[a-z0-9_\-\.]+\.[a-z]{2,}(?:\/[^\s,;]*)?|"
            r"\b[a-z0-9_\-\.]+\.(?:com|org|in|net|co\.in|io|ai|biz|info|gov\.in|edu\.in|me|co|app|dev)(?:\/[^\s,;]*)?\b"
        )
        email_domains = [em.split("@")[-1].lower() for em in found_emails if "@" in em]

        for line in lines:
            # Strip emails from line first to prevent extracting email domain as a website
            temp_line = re.sub(r"\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b", " ", line)

            # Check for explicit website label (require word boundary & delimiter so 'websitename.com' isn't split at 'site')
            label_match = re.search(
                r"\b(?:Website|Web|URL|Site)\s*[:\-]\s*([^\s,;]+)", temp_line, re.IGNORECASE
            )
            if label_match:
                cand = label_match.group(1).strip(".,;:()<>[]\"' ")
                cand = re.sub(r"^www[a-z]?[\.:,\s]*", "www.", cand, flags=re.IGNORECASE)
                if cand.lower().startswith("www.") and "." not in cand[4:]:
                    fixed_body = re.sub(
                        r"(?<=[a-zA-Z0-9]{3})(com|in|org|net|co)$",
                        r".\1",
                        cand[4:],
                        flags=re.IGNORECASE,
                    )
                    cand = f"www.{fixed_body}"
                if "." in cand and cand.lower() not in [w.lower() for w in websites]:
                    websites.append(cand)
                    continue

            for match in web_re.findall(temp_line):
                cleaned = match.strip(".,;:()<>[]\"' ")
                lower_cleaned = cleaned.lower()
                if lower_cleaned in email_domains and not lower_cleaned.startswith(("http", "www")):
                    continue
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
        # More permissive than before: catches 10-digit mobiles, landlines with
        # separators, and international numbers while excluding short PIN codes.
        phone_re = re.compile(
            r"(?:\+?\d{1,3}[\s\-\.]?)?\(?\d{2,5}\)?[\s\-\.]?\d{3,5}[\s\-\.]?\d{3,5}"
        )

        for line in lines:
            # If line has an explicit phone label, split by comma/slash so each
            # number is evaluated independently.
            if re.search(r"(?:phone|mobile|mob|tel|call|contact|ph)\s*[:\-]", line, re.IGNORECASE):
                line = re.sub(r"[,/|]", " ", line)

            for match in phone_re.findall(line):
                candidate = match.strip(" ,;:-/|")
                digits = re.sub(r"\D", "", candidate)
                # Keep phones with 10 to 13 digits
                if 10 <= len(digits) <= 13:
                    # Ignore repetition like 0000000000
                    if len(set(digits)) > 1:
                        # Format cleanly
                        if len(digits) == 12 and digits.startswith("91") and not candidate.startswith("+"):
                            formatted = f"+91 {digits[2:7]} {digits[7:]}"
                        elif len(digits) == 10 and digits[0] in "6789" and not candidate.startswith("+"):
                            formatted = f"+91 {digits[:5]} {digits[5:]}"
                        else:
                            formatted = candidate

                        if formatted not in phones and not any(
                            digits == re.sub(r"\D", "", p) for p in phones
                        ):
                            phones.append(formatted)

        return phones

    @staticmethod
    def guess_name(
        lines: list[str],
        used_lines: set,
        found_emails: list[str],
        designation: str = "",
    ) -> str:
        """
        Guesses Name as the first leftover line with 2 to 4 words, with a
        1-word fallback when OCR joins first and last name (e.g. 'JHONMICHAL').

        * Allows titles (Dr., Mr., Mrs., Ms., Shri.) and initials (J., K.).
        * Allows hyphenated names.
        * Skips URLs, emails, noise headers, and company/address lines.
        """
        noise_words = {
            "phone", "mobile", "email", "website", "address", "fax", "tel", "mob",
            "office", "branch", "head", "visit", "www", "http", "https", "card",
            "call", "contact", "scan", "gstin", "pan", "cin", "iso", "registered",
            "factory", "corporate", "studio", "art", "visual", "services", "solutions",
            "welcome", "thank", "thanks", "india",
        }

        candidates_multi = []
        candidates_single = []

        for idx, line in enumerate(lines):
            if line in used_lines:
                continue

            if any(em.lower() in line.lower() for em in found_emails):
                continue
            # Skip obvious URL / handle lines
            if any(sym in line for sym in ["@", "http://", "https://", "www."]):
                continue

            clean = re.sub(
                r"^(?:Name|Mr\.?|Mrs\.?|Ms\.?|Shri\.?|Dr\.?)\s*[:\-]\s*",
                "",
                line,
                flags=re.IGNORECASE,
            ).strip()
            words = clean.split()

            if 2 <= len(words) <= 4:
                is_valid = True
                for w in words:
                    stripped = w.rstrip(".").replace("-", "").replace("'", "")
                    if not stripped.isalpha() or stripped.lower() in noise_words:
                        is_valid = False
                        break

                if is_valid and 4 <= len(clean) <= 45:
                    candidates_multi.append((idx, clean))

            elif len(words) == 1:
                stripped = words[0].rstrip(".").replace("-", "").replace("'", "")
                if (
                    stripped.isalpha()
                    and 5 <= len(stripped) <= 30
                    and stripped.lower() not in noise_words
                ):
                    candidates_single.append((idx, clean))

        # Prefer a multi-word name; if designation line is known, prioritize the
        # candidate immediately preceding the designation line.
        desig_idx = lines.index(designation) if designation and designation in lines else -1

        if candidates_multi:
            if desig_idx > 0:
                for idx, val in candidates_multi:
                    if idx == desig_idx - 1:
                        return val
            return candidates_multi[0][1]

        if candidates_single:
            if desig_idx > 0:
                for idx, val in candidates_single:
                    if idx == desig_idx - 1:
                        return val
            return candidates_single[0][1]

        return ""

    @staticmethod
    def guess_designation(lines: list[str]) -> str:
        """Guesses designation from lines matching executive/managerial keywords."""
        for line in lines:
            lower = line.lower()
            for kw in DESIGNATION_KEYWORDS:
                # Always use word boundaries so "partner" doesn't match "partners"
                pattern = rf"\b{re.escape(kw)}\b"
                if re.search(pattern, lower):
                    cleaned = re.sub(
                        r"^(?:Designation|Post|Role|Title)\s*[:\-]\s*", "", line, flags=re.IGNORECASE
                    ).strip()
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
                if re.search(pattern, lower) or lower.endswith(kw):
                    cleaned = re.sub(
                        r"^(?:Company|Firm|M\/s\.?|Org)\s*[:\-]\s*", "", line, flags=re.IGNORECASE
                    ).strip()
                    return cleaned

        # Fallback: check first 3 lines for uppercase title header
        for line in lines[:3]:
            if line != guessed_designation and len(line) >= 4 and len(line.split()) <= 6:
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

        phone_line_re = re.compile(
            r"(?:\+?\d{1,3}[\s\-\.]?)?\(?\d{2,5}\)?[\s\-\.]?\d{3,5}[\s\-\.]?\d{3,5}"
        )

        for line in lines:
            if line in excluded_lines:
                continue
            lower = line.lower()
            has_pin = bool(pin_re.search(line))
            has_addr_kw = any(re.search(rf"\b{re.escape(kw)}\b", lower) for kw in ADDRESS_KEYWORDS)

            # Skip lines that are purely phone numbers (label + digits) unless they
            # also contain a PIN code or street address info.
            is_phone_line = bool(phone_line_re.search(line)) and not has_pin
            if is_phone_line:
                continue

            # Skip standalone office section headers if they do not contain street/PIN info
            if any(re.search(hp, lower) for hp in header_skip_patterns) and not has_pin:
                continue

            if has_pin or has_addr_kw:
                # Strip address label prefix if present
                clean_addr = re.sub(
                    r"^(?:Address|Off(?:ice)?\.?|Regd\.?\s*Off(?:ice)?\.?|Add\.)\s*[:\-]\s*",
                    "",
                    line,
                    flags=re.IGNORECASE,
                ).strip()
                if clean_addr and clean_addr not in addr_lines:
                    addr_lines.append(clean_addr)

        raw_addr = ", ".join(addr_lines)
        # Normalize double commas and extra spaces
        raw_addr = re.sub(r",\s*,+", ", ", raw_addr)
        raw_addr = re.sub(r"\s+", " ", raw_addr).strip(" ,")
        return raw_addr

    # ------------------------------------------------------------------
    # Master parse
    # ------------------------------------------------------------------

    @classmethod
    def parse(cls, raw_text: str, lines: list[str] = None, detections: list[dict] = None) -> dict:
        """Master parsing method coordinating extraction of all card fields.

        Parameters
        ----------
        raw_text : str
            Full merged OCR text (front + optional back).
        lines : list[str], optional
            Pre-split cleaned lines. If omitted, derived from raw_text.
        detections : list[dict], optional
            RapidOCR detections with ``text``, ``y``, ``x`` and ``score`` keys.
            When provided, position and confidence are used to order and filter
            the lines before field extraction.
        """
        if lines is None:
            lines = cls.clean_lines(raw_text)

        # Use position-aware detections if available
        if detections is not None:
            lines = [d["text"] for d in cls._filter_detections(detections)]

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

        name = cls.guess_name(lines, used_lines, emails, designation=designation)

        return {
            "name": name,
            "designation": designation,
            "company": company,
            "phones": ", ".join(phones),
            "emails": ", ".join(emails),
            "website": ", ".join(websites),
            "address": address,
            "raw_text": raw_text,
        }
