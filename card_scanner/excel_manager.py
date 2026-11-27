"""
Excel Storage and Formatting Manager using openpyxl.
Handles sheet styling, row appending, and Excel locked-file detection.
"""

import os
import datetime
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from .config import EXCEL_COLUMNS
from .settings_manager import SettingsManager

class ExcelManager:
    """Manages appending business card records to Excel."""

    @staticmethod
    def get_current_excel_path() -> str:
        """Returns the configured or default Excel path."""
        return SettingsManager().get_excel_path()

    @staticmethod
    def save_card(data: dict, file_path: str = None) -> int:
        """
        Appends one row of card data to the target Excel file.
        Creates file with bold headers and frozen top row if missing.
        Returns the new total count of saved cards.
        Raises PermissionError if file is locked in Excel.
        """
        target_path = file_path or ExcelManager.get_current_excel_path()
        target_dir = os.path.dirname(os.path.abspath(target_path))
        if target_dir:
            os.makedirs(target_dir, exist_ok=True)

        file_exists = os.path.isfile(target_path)

        if not file_exists:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Cards"

            # Create header row
            headers = [col[0] for col in EXCEL_COLUMNS]
            ws.append(headers)

            # Style header row
            header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
            header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
            header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
            thin_border = Border(
                left=Side(style="thin", color="CBD5E1"),
                right=Side(style="thin", color="CBD5E1"),
                top=Side(style="thin", color="CBD5E1"),
                bottom=Side(style="thin", color="CBD5E1")
            )

            ws.row_dimensions[1].height = 28
            for col_idx, (col_name, col_width) in enumerate(EXCEL_COLUMNS, 1):
                cell = ws.cell(row=1, column=col_idx)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = header_align
                cell.border = thin_border
                ws.column_dimensions[get_column_letter(col_idx)].width = col_width

            # Freeze top row
            ws.freeze_panes = "A2"
        else:
            wb = openpyxl.load_workbook(target_path)
            if "Cards" in wb.sheetnames:
                ws = wb["Cards"]
            else:
                ws = wb.create_sheet("Cards")
                headers = [col[0] for col in EXCEL_COLUMNS]
                ws.append(headers)
                ws.freeze_panes = "A2"

        # Construct row values matching EXCEL_COLUMNS order
        row_values = [
            data.get("name", ""),
            data.get("designation", ""),
            data.get("company", ""),
            data.get("phones", ""),
            data.get("emails", ""),
            data.get("website", ""),
            data.get("address", ""),
            data.get("sides", 1),
            data.get("front_path", ""),
            data.get("back_path", ""),
            data.get("raw_text", ""),
            data.get("scanned_on", datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ]

        ws.append(row_values)
        new_row_idx = ws.max_row
        ws.row_dimensions[new_row_idx].height = 22

        cell_border = Border(
            left=Side(style="thin", color="E2E8F0"),
            right=Side(style="thin", color="E2E8F0"),
            top=Side(style="thin", color="E2E8F0"),
            bottom=Side(style="thin", color="E2E8F0")
        )

        for col_idx in range(1, len(row_values) + 1):
            cell = ws.cell(row=new_row_idx, column=col_idx)
            cell.border = cell_border
            cell.alignment = Alignment(vertical="center", wrap_text=True)

        # Save workbook (raises PermissionError if locked)
        wb.save(target_path)
        total_cards = ws.max_row - 1
        return total_cards

    @staticmethod
    def get_card_count(file_path: str = None) -> int:
        """Returns the total number of cards currently saved in the Excel file."""
        target_path = file_path or ExcelManager.get_current_excel_path()
        if not os.path.isfile(target_path):
            return 0
        try:
            wb = openpyxl.load_workbook(target_path, read_only=True)
            if "Cards" in wb.sheetnames:
                ws = wb["Cards"]
                return max(0, ws.max_row - 1)
        except Exception:
            pass
        return 0
