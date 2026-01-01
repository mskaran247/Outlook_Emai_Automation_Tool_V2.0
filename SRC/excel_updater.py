import openpyxl
import os
import traceback
import re
from openpyxl.styles import Font

class ExcelUpdater:
    def __init__(self, full_path, status_column_header, status_value_cell, header_label_cell=None):
        """
        Initializes the ExcelUpdater.

        Args:
            full_path (str): The full, absolute path to the Excel file.
            status_column_header (str): The text expected in the header cell (for verification).
            status_value_cell (str): The cell to update with the status (e.g., 'C2').
            header_label_cell (str, optional): The cell where the header label is located (e.g., 'C4'). Defaults to None.
        """
        self.full_path = full_path
        self.status_column_header_text = status_column_header.strip() if status_column_header else "Status"
        self.status_value_cell = status_value_cell.upper().strip()
        self.header_label_cell = header_label_cell.upper().strip() if header_label_cell else None

        if not re.match(r'^[A-Z]+[1-9][0-9]*$', self.status_value_cell):
            raise ValueError(f"Invalid Status Value Cell format: '{status_value_cell}'. Must be like 'A1', 'C2'.")

        if self.header_label_cell and not re.match(r'^[A-Z]+[1-9][0-9]*$', self.header_label_cell):
            print(f"Warning: Invalid Header Label Cell format '{header_label_cell}'. It will be ignored.")
            self.header_label_cell = None

    def _get_or_create_sheet(self, workbook):
        """Gets the active sheet or creates one if none exists."""
        return workbook.active if workbook.sheetnames else workbook.create_sheet("Status Dashboard")

    def _parse_cell_address(self, cell_address):
        """Parses a cell address like 'C2' into (row_idx, col_idx) (1-based)."""
        match = re.match(r'([A-Z]+)([1-9][0-9]*)', cell_address)
        if not match:
            raise ValueError(f"Invalid cell address format: {cell_address}")
        col_str, row_str = match.groups()
        col_idx = openpyxl.utils.cell.column_index_from_string(col_str)
        row_idx = int(row_str)
        return row_idx, col_idx

    def update_status(self, status_value, color="black"):
        """
        Updates the specific status cell defined during initialization.
        This is the primary method used by the email processor.
        """
        return self.update_cell(self.status_value_cell, status_value, color)

    def update_cell(self, cell_address, value, color="black"):
        """
        NEW & GENERIC: Updates any given cell in the Excel sheet with a value and color.
        """
        try:
            if not os.path.exists(self.full_path):
                # Create workbook if it doesn't exist
                workbook = openpyxl.Workbook()
                self._get_or_create_sheet(workbook)
                workbook.save(self.full_path)
                print(f"Debug: Created new Excel file: {self.full_path}")

            workbook = openpyxl.load_workbook(self.full_path)
            sheet = self._get_or_create_sheet(workbook)

            row, col = self._parse_cell_address(cell_address)
            cell = sheet.cell(row=row, column=col)
            cell.value = value
            
            if color.lower() == "green":
                cell.font = Font(color="008000")
            elif color.lower() == "red":
                cell.font = Font(color="FF0000")
            else:
                cell.font = Font(color="000000")
            
            print(f"Debug: Updated cell '{cell_address}' to '{value}' with color '{color}'.")
            workbook.save(self.full_path)
            return True
        except ValueError as ve:
            print(f"Configuration Error updating cell '{cell_address}': {ve}")
            return False
        except Exception as e:
            print(f"Error updating Excel file '{self.full_path}': {e}")
            traceback.print_exc()
            return False

    def read_cell(self, cell_address):
        """
        NEW: Reads the value from any given cell in the Excel sheet.
        """
        try:
            if not os.path.exists(self.full_path):
                print(f"Warning: Excel file not found at '{self.full_path}'. Cannot read cell.")
                return None

            workbook = openpyxl.load_workbook(self.full_path, data_only=True) # data_only=True to get values, not formulas
            sheet = self._get_or_create_sheet(workbook)

            row, col = self._parse_cell_address(cell_address)
            
            if row > sheet.max_row or col > sheet.max_column:
                return None # Cell is outside the used range
                
            return sheet.cell(row=row, column=col).value

        except ValueError as ve:
            print(f"Configuration Error reading cell '{cell_address}': {ve}")
            return None
        except Exception as e:
            print(f"Error reading Excel file '{self.full_path}': {e}")
            traceback.print_exc()
            return None

if __name__ == "__main__":
    # Example usage for testing the revised class
    test_dir = os.path.join(os.path.dirname(__file__), "data")
    if not os.path.exists(test_dir):
        os.makedirs(test_dir)
        
    test_excel_path = os.path.join(test_dir, "Test_Status_Sheet.xlsx")
    if os.path.exists(test_excel_path):
        os.remove(test_excel_path)

    print(f"--- Testing with Excel file: {test_excel_path} ---")

    # Initialize updater for a specific job's target cell
    updater = ExcelUpdater(full_path=test_excel_path,
                           status_column_header="Job Status",
                           status_value_cell="C2")

    print("\n1. Updating the primary status cell using update_status()")
    updater.update_status("Job Succeeded", color="green")

    print("\n2. Reading the value from the status cell")
    value = updater.read_cell("C2")
    print(f"  Value in C2 is: '{value}'")

    print("\n3. Updating a different, arbitrary cell using update_cell()")
    updater.update_cell("D5", "Manual Update", color="red")
    
    print("\n4. Reading the value from the arbitrary cell")
    value = updater.read_cell("D5")
    print(f"  Value in D5 is: '{value}'")

    print(f"\nDone. Check the test file at: {test_excel_path}")
