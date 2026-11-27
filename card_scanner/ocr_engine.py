"""
RapidOCR Engine & Image Preprocessing Module.
100% offline ONNX-based OCR with bundled models.
"""

import os
import re
from pathlib import Path
from PIL import Image, ImageOps
import numpy as np
from rapidocr_onnxruntime import RapidOCR
from .config import OCR_TARGET_MAX_DIM

class OCREngine:
    """Manages image preprocessing and RapidOCR execution."""

    _engine_instance = None

    @classmethod
    def get_engine(cls) -> RapidOCR:
        """Lazy-loaded singleton of the RapidOCR engine."""
        if cls._engine_instance is None:
            cls._engine_instance = RapidOCR()
        return cls._engine_instance

    @staticmethod
    def preprocess_image(image_path: str, upscale: bool = True) -> Image.Image:
        """
        Preprocesses a business card image for optimal OCR:
        1. Fix EXIF orientation (mobile phone camera pictures).
        2. Convert to RGB.
        3. Downscale very large photos (> 2200px) to keep inference crisp and fast.
        4. Optionally upscale smaller clean cards to ~2000px (LANCZOS).
        """
        if not os.path.isfile(image_path):
            raise FileNotFoundError(f"Image not found: {image_path}")

        img = Image.open(image_path)

        # 1. Fix EXIF orientation
        try:
            img = ImageOps.exif_transpose(img)
        except Exception:
            pass

        # 2. Ensure RGB
        img = img.convert("RGB")

        w, h = img.size
        max_dim = max(w, h)
        resample = getattr(Image, "Resampling", Image).LANCZOS

        # 3. Downscale huge camera images so OCR runs fast and accurately
        if max_dim > 2200:
            scale = 2200.0 / float(max_dim)
            img = img.resize((int(round(w * scale)), int(round(h * scale))), resample=resample)
        elif upscale and 0 < max_dim < OCR_TARGET_MAX_DIM:
            scale = OCR_TARGET_MAX_DIM / float(max_dim)
            new_w = int(round(w * scale))
            new_h = int(round(h * scale))
            img = img.resize((new_w, new_h), resample=resample)

        return img

    @staticmethod
    def normalize_ocr_line(text: str) -> str:
        """
        Cleans and splits OCR text:
        - Inserts spaces in CamelCase tokens (e.g. 'VikramSinghania' -> 'Vikram Singhania').
        - Splits honorific titles attached to names (e.g. 'Dr.Priya' -> 'Dr. Priya').
        - Adds space after colons in labels (e.g. 'Email:test@' -> 'Email: test@').
        - Adds spaces around ampersands ('&').
        """
        line = text.strip()
        if not line:
            return ""

        # Avoid breaking URLs, emails, or domain names with CamelCase
        if not re.search(r"https?://|www\.|@|\.[a-z]{2,}\b", line):
            # Split CamelCase words
            line = re.sub(r"([a-z])([A-Z])", r"\1 \2", line)
            # Split honorific titles (e.g. 'Dr.Priya', 'Dr.J.K.', 'Mr.Oliver')
            line = re.sub(r"\b(Dr|Mr|Mrs|Ms|Er|Ar|Prof|Shri)\.([A-Z])", r"\1. \2", line)

        # Add space after colons in labels
        if not re.search(r"https?://", line):
            line = re.sub(r":(?=[^\s/])", r": ", line)

        # Add space around &
        line = re.sub(r"(?<=\w)&(?=\w)", r" & ", line)

        # Normalize whitespace
        line = re.sub(r"\s+", " ", line).strip()
        return line

    @staticmethod
    def _score_results(results: list) -> tuple[float, float]:
        """Scores an OCR pass using mean confidence and word spacing richness."""
        if not results:
            return 0.0, 0.0
        scores = [float(sc) for _, _, sc in results]
        mean_conf = sum(scores) / len(scores)
        spaces = sum(t.count(" ") for _, t, _ in results)
        # Prefer sharper confidence while rewarding separated words over glued tokens
        composite = mean_conf + 0.004 * min(spaces, 25)
        return composite, mean_conf

    @classmethod
    def recognize_image(cls, image_path: str) -> list[dict]:
        """
        Runs RapidOCR on an image file using adaptive resolution selection:
        compares native resolution vs upscaled resolution and picks the sharpest
        result so both compressed low-res JPEGs and crisp PNGs extract cleanly.
        Returns sorted list of detections: [{"text": str, "score": float, "box": list, "y": float, "x": float}]
        """
        engine = cls.get_engine()

        native_img = cls.preprocess_image(image_path, upscale=False)
        res_native, _ = engine(np.array(native_img))
        res_native = res_native or []

        best_results = res_native
        max_dim = max(native_img.size)
        if 0 < max_dim < OCR_TARGET_MAX_DIM:
            up_img = cls.preprocess_image(image_path, upscale=True)
            res_up, _ = engine(np.array(up_img))
            res_up = res_up or []

            comp_nat, mean_nat = cls._score_results(res_native)
            comp_up, mean_up = cls._score_results(res_up)

            # Only choose upscaled output if it improves composite quality AND
            # does not significantly degrade character confidence (e.g. JPEG ringing).
            if comp_up > comp_nat and mean_up >= mean_nat - 0.015:
                best_results = res_up

        if not best_results:
            return []

        detections = []
        for box, raw_text, score in best_results:
            cleaned = cls.normalize_ocr_line(raw_text)
            if not cleaned:
                continue

            # Compute center coordinates
            y_center = sum(pt[1] for pt in box) / 4.0
            x_center = sum(pt[0] for pt in box) / 4.0

            detections.append({
                "text": cleaned,
                "raw_text": raw_text,
                "score": float(score),
                "box": box,
                "y": y_center,
                "x": x_center
            })

        # Sort by vertical position (top to bottom), then horizontal (left to right)
        detections.sort(key=lambda d: (d["y"] // 25, d["x"]))
        return detections

    @classmethod
    def extract_full_text(cls, front_path: str, back_path: str = None) -> tuple[str, list[str], list[dict]]:
        """
        Extracts and merges text from front and optional back image.
        Returns (merged_raw_text, list_of_lines, list_of_detections).

        Each detection dict has: text, raw_text, score, box, y, x.
        """
        front_dets = cls.recognize_image(front_path)
        front_lines = [d["text"] for d in front_dets]

        if not back_path:
            full_text = "\n".join(front_lines)
            return full_text, front_lines, front_dets

        back_dets = cls.recognize_image(back_path)
        back_lines = [d["text"] for d in back_dets]

        full_text = (
            "--- FRONT SIDE ---\n"
            + "\n".join(front_lines)
            + "\n\n--- BACK SIDE ---\n"
            + "\n".join(back_lines)
        )
        all_lines = front_lines + back_lines
        all_dets = front_dets + back_dets
        return full_text, all_lines, all_dets
