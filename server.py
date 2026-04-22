from fastmcp import FastMCP
import openpyxl
import os
import shutil
from datetime import datetime
from openpyxl.styles import Font, PatternFill

mcp = FastMCP("Private_Excel_Reader")

@mcp.tool()
def list_excel_sheets(file_path: str) -> str:
    """
    Lists all available sheet names in the specified Excel (.xlsx) file.
    Use this to find the correct sheet name before reading.
    """
    if not os.path.exists(file_path):
        return f"ERROR: File not found at path: {file_path}"
    
    if not file_path.endswith('.xlsx'):
        return "ERROR: The provided file is not an Excel (.xlsx) format."

    try:
        # read_only=True makes it much faster just to read metadata
        wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
        sheets = wb.sheetnames
        wb.close()
        
        result = f"Available sheets in {os.path.basename(file_path)}:\n"
        for sheet in sheets:
            result += f"- {sheet}\n"
            
        return result
    except Exception as e:
        return f"ERROR occurred while reading the file: {str(e)}"
    
@mcp.tool()
def read_excel(file_path: str, sheet_name: str = None) -> str:
    """
    Reads a local Excel (.xlsx) file and returns its data as a Markdown table.
    Automatically detects table size and reads only populated cells.
    Optionally specify a 'sheet_name' to read a specific sheet, otherwise reads the active one.
    """
    if not os.path.exists(file_path):
        return f"ERROR: File not found at path: {file_path}"
    
    if not file_path.endswith('.xlsx'):
        return "ERROR: The provided file is not an Excel (.xlsx) format."

    try:
        wb = openpyxl.load_workbook(file_path, data_only=True)
        
        # Handle specific sheet selection
        if sheet_name:
            if sheet_name not in wb.sheetnames:
                return f"ERROR: Sheet '{sheet_name}' not found. Available sheets: {', '.join(wb.sheetnames)}"
            sheet = wb[sheet_name]
        else:
            sheet = wb.active
        
        # 1. Collect actual data (filter out completely empty rows automatically)
        valid_rows = []
        for row in sheet.iter_rows(values_only=True):
            # Check if there is at least ONE non-empty cell in the row
            if any(cell is not None and str(cell).strip() != "" for cell in row):
                # Clean cells (replace None with empty string)
                cleaned_row = [str(cell).strip() if cell is not None else "" for cell in row]
                valid_rows.append(cleaned_row)

        if not valid_rows:
            return f"The sheet '{sheet.title}' exists but is completely empty."

        # 2. Normalize column counts
        max_columns = max(len(row) for row in valid_rows)

        markdown_result = f"Content of {os.path.basename(file_path)} (Sheet: {sheet.title}):\n\n"

        # 3. Build Markdown table
        for index, row in enumerate(valid_rows):
            # Pad the row with empty cells if it's shorter than the longest row
            padded_row = row + [""] * (max_columns - len(row))
            
            markdown_result += "| " + " | ".join(padded_row) + " |\n"
            
            # Insert separator line after the first row (header)
            if index == 0:
                separator = ["---"] * max_columns
                markdown_result += "| " + " | ".join(separator) + " |\n"

        # VRAM protection: truncate if the table is gigantic
        if len(markdown_result) > 60000:
             return markdown_result[:60000] + "\n\n... [TABLE TOO LONG, TRUNCATED TO PROTECT MEMORY]"

        return markdown_result

    except Exception as e:
        return f"ERROR occurred while processing the file: {str(e)}"

@mcp.tool()
def append_row_to_excel(file_path: str, row_data: list, sheet_name: str = None) -> str:
    """
    Appends a new row of data to the end of a specified Excel (.xlsx) file.
    The 'row_data' should be a list of values (e.g., ["John", 25, "New York"]).
    If 'sheet_name' is provided, it appends to that specific sheet, otherwise to the active one.
    """
    if not os.path.exists(file_path):
        return f"ERROR: File not found at path: {file_path}"
    
    if not file_path.endswith('.xlsx'):
        return "ERROR: The provided file is not an Excel (.xlsx) format."

    if not isinstance(row_data, list):
         return "ERROR: The 'row_data' parameter must be a list of values."

    try:
        # CRITICAL: Do NOT use data_only=True here, otherwise saving will destroy all existing formulas!
        wb = openpyxl.load_workbook(file_path)
        
        # Handle specific sheet selection
        if sheet_name:
            if sheet_name not in wb.sheetnames:
                return f"ERROR: Sheet '{sheet_name}' not found. Available sheets: {', '.join(wb.sheetnames)}"
            sheet = wb[sheet_name]
        else:
            sheet = wb.active
            
        # Append the new row at the first available empty row
        sheet.append(row_data)
        
        # Save the changes
        wb.save(file_path)
        
        return f"SUCCESS: A new row with {len(row_data)} items was successfully appended to '{sheet.title}' in {os.path.basename(file_path)}."

    except PermissionError:
        return "ERROR: Permission denied. Please make sure the Excel file is closed and not open in another program."
    except Exception as e:
        return f"ERROR occurred while modifying the file: {str(e)}"
    
@mcp.tool()
def insert_column_to_excel(file_path: str, column_data: list, column_index: int, sheet_name: str = None) -> str:
    """
    Inserts a new column of data into a specified Excel (.xlsx) file at the given column index.
    Existing columns from this index onwards will be shifted to the right.
    
    IMPORTANT: 'column_index' is 1-based (1 = Column A, 2 = Column B, 3 = Column C, etc.).
    The 'column_data' should be a list of values, usually starting with the header 
    (e.g., ["AI Answers", "Yes", "No", "Maybe"]).
    """
    if not os.path.exists(file_path):
        return f"ERROR: File not found at path: {file_path}"
    
    if not file_path.endswith('.xlsx'):
        return "ERROR: The provided file is not an Excel (.xlsx) format."

    if not isinstance(column_data, list):
         return "ERROR: The 'column_data' parameter must be a list of values."
         
    if not isinstance(column_index, int) or column_index < 1:
         return "ERROR: 'column_index' must be an integer greater than or equal to 1."

    try:
        # Load without data_only=True to protect existing formulas
        wb = openpyxl.load_workbook(file_path)
        
        if sheet_name:
            if sheet_name not in wb.sheetnames:
                return f"ERROR: Sheet '{sheet_name}' not found. Available sheets: {', '.join(wb.sheetnames)}"
            sheet = wb[sheet_name]
        else:
            sheet = wb.active
            
        # 1. Insert an empty column at the specified index
        # This automatically shifts existing data to the right
        sheet.insert_cols(column_index)
        
        # 2. Populate the newly inserted column with data
        # Excel rows are also 1-based
        for row_idx, value in enumerate(column_data, start=1):
            sheet.cell(row=row_idx, column=column_index, value=value)
        
        wb.save(file_path)
        
        return f"SUCCESS: Inserted a new column with {len(column_data)} values at index {column_index} in '{sheet.title}'."

    except PermissionError:
        return "ERROR: Permission denied. Please make sure the Excel file is closed and not open in another program."
    except Exception as e:
        return f"ERROR occurred while modifying the file: {str(e)}"
    
@mcp.tool()
def update_excel_cell(file_path: str, cell_coordinate: str, new_value: str, sheet_name: str = None) -> str:
    """
    Updates the value of a specific single cell in an Excel (.xlsx) file.
    'cell_coordinate' must be a standard Excel reference (e.g., 'A1', 'B2', 'C10').
    If 'sheet_name' is provided, it updates that specific sheet, otherwise the active one.
    If you need to calculate sums or averages, just write standard Excel formulas starting with '=' into the cells.
    """
    if not os.path.exists(file_path):
        return f"ERROR: File not found at path: {file_path}"
    
    if not file_path.endswith('.xlsx'):
        return "ERROR: The provided file is not an Excel (.xlsx) format."

    try:
        # Load without data_only=True to protect existing formulas
        wb = openpyxl.load_workbook(file_path)
        
        # Handle specific sheet selection
        if sheet_name:
            if sheet_name not in wb.sheetnames:
                return f"ERROR: Sheet '{sheet_name}' not found. Available sheets: {', '.join(wb.sheetnames)}"
            sheet = wb[sheet_name]
        else:
            sheet = wb.active
            
        # Ensure coordinate is uppercase (e.g., 'a1' becomes 'A1')
        formatted_coordinate = str(cell_coordinate).upper()
        
        # Update the cell value
        sheet[formatted_coordinate].value = new_value
        
        # Save the changes
        wb.save(file_path)
        
        return f"SUCCESS: Cell {formatted_coordinate} successfully updated to '{new_value}' in sheet '{sheet.title}'."

    except ValueError as ve:
        # Catch specific openpyxl errors for invalid cell coordinates (e.g., "2B" instead of "B2")
        return f"ERROR: Invalid cell coordinate provided ('{cell_coordinate}'). Please use standard format like 'A1' or 'B2'. Details: {str(ve)}"
    except PermissionError:
        return "ERROR: Permission denied. Please make sure the Excel file is closed and not open in another program."
    except Exception as e:
        return f"ERROR occurred while updating the cell: {str(e)}"
    
@mcp.tool()
def search_in_excel(file_path: str, search_term: str, sheet_name: str = None, exact_match: bool = False) -> str:
    """
    CRITICAL FOR LARGE FILES: Use this tool to find specific data in massive Excel files 
    instead of reading the whole file. 
    
    Searches for a specific 'search_term' in the Excel (.xlsx) file and returns a list of 
    cell coordinates (e.g., 'A5', 'C12') and their exact values where the term was found.
    If 'exact_match' is True, it matches the whole cell content. Otherwise, it does a partial match.
    """
    if not os.path.exists(file_path):
        return f"ERROR: File not found at path: {file_path}"
    
    if not file_path.endswith('.xlsx'):
        return "ERROR: The provided file is not an Excel (.xlsx) format."

    try:
        # data_only=True is safe here because we are only reading
        wb = openpyxl.load_workbook(file_path, data_only=True, read_only=True)
        
        if sheet_name:
            if sheet_name not in wb.sheetnames:
                return f"ERROR: Sheet '{sheet_name}' not found. Available sheets: {', '.join(wb.sheetnames)}"
            sheet = wb[sheet_name]
        else:
            sheet = wb.active

        search_term_str = str(search_term).lower() if not exact_match else str(search_term)
        results = []
        max_results = 50 # Limit to avoid context overflow if the search term is too common

        for row in sheet.iter_rows():
            for cell in row:
                if cell.value is not None:
                    cell_val_str = str(cell.value)
                    
                    match_found = False
                    if exact_match and cell_val_str == search_term_str:
                        match_found = True
                    elif not exact_match and search_term_str in cell_val_str.lower():
                        match_found = True
                        
                    if match_found:
                        results.append(f"- Cell {cell.coordinate}: '{cell.value}'")
                        if len(results) >= max_results:
                            wb.close()
                            return f"Search results for '{search_term}' in '{sheet.title}':\n" + "\n".join(results) + f"\n\n... [LIMIT REACHED: Showing first {max_results} results. Please make your search term more specific.]"

        wb.close()
        
        if not results:
            return f"No matches found for '{search_term}' in sheet '{sheet.title}'."
            
        return f"Search results for '{search_term}' in '{sheet.title}':\n" + "\n".join(results)

    except Exception as e:
        return f"ERROR occurred while searching the file: {str(e)}"
    
@mcp.tool()
def read_excel_range(file_path: str, range_string: str, sheet_name: str = None) -> str:
    """
    EXTREMELY IMPORTANT FOR LARGE FILES: If the user asks about a specific section or if 
    'search_in_excel' returned a coordinate (e.g., 'C5'), use this tool to read the surrounding 
    context (e.g., 'A1:E10') to save memory.
    
    Reads a specific range of cells (e.g., 'A1:D10') from an Excel (.xlsx) file and 
    returns the data as a formatted Markdown table.
    """
    if not os.path.exists(file_path):
        return f"ERROR: File not found at path: {file_path}"
    
    if not file_path.endswith('.xlsx'):
        return "ERROR: The provided file is not an Excel (.xlsx) format."

    try:
        # Use data_only=True to get formula results, not the formulas themselves
        wb = openpyxl.load_workbook(file_path, data_only=True)
        
        if sheet_name:
            if sheet_name not in wb.sheetnames:
                return f"ERROR: Sheet '{sheet_name}' not found. Available sheets: {', '.join(wb.sheetnames)}"
            sheet = wb[sheet_name]
        else:
            sheet = wb.active

        # Get the cells in the specified range
        try:
            cell_range = sheet[range_string]
        except Exception as range_e:
            return f"ERROR: Invalid range format '{range_string}'. Please use format like 'A1:D10'. Details: {str(range_e)}"

        # Handle the case where the range is a single cell (returns a single Cell, not a tuple of tuples)
        if not isinstance(cell_range, tuple):
            val = str(cell_range.value) if cell_range.value is not None else ""
            return f"Content of cell {range_string} in '{sheet.title}':\n| {range_string} |\n|---|\n| {val} |"

        # Process multiple cells into a Markdown table
        markdown_result = f"Content of range {range_string} in {os.path.basename(file_path)} (Sheet: {sheet.title}):\n\n"
        
        max_cols = len(cell_range[0])
        
        for index, row in enumerate(cell_range):
            row_values = [str(cell.value).strip() if cell.value is not None else "" for cell in row]
            markdown_result += "| " + " | ".join(row_values) + " |\n"
            
            # Add Markdown separator after the first row
            if index == 0:
                separator = ["---"] * max_cols
                markdown_result += "| " + " | ".join(separator) + " |\n"

        # VRAM protection just in case the AI asks for 'A1:Z100000'
        if len(markdown_result) > 40000:
             return markdown_result[:40000] + "\n\n... [RANGE TOO LARGE, TRUNCATED TO PROTECT MEMORY]"

        return markdown_result

    except Exception as e:
        return f"ERROR occurred while reading the range: {str(e)}"
    
@mcp.tool()
def delete_excel_row(file_path: str, row_index: int, sheet_name: str = None) -> str:
    """
    Deletes a specific row from an Excel (.xlsx) file based on its index.
    Existing rows below it will be shifted up.
    
    SAFETY FEATURE: Automatically creates a backup copy of the file in the same directory 
    before performing the deletion, so no data is permanently lost if a mistake is made.
    
    IMPORTANT: 'row_index' is 1-based (1 = Row 1, 2 = Row 2, etc.).
    """
    if not os.path.exists(file_path):
        return f"ERROR: File not found at path: {file_path}"
    
    if not file_path.endswith('.xlsx'):
        return "ERROR: The provided file is not an Excel (.xlsx) format."

    if not isinstance(row_index, int) or row_index < 1:
         return "ERROR: 'row_index' must be an integer greater than or equal to 1."

    try:
        # 1. Create a safe backup before doing anything destructive
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_path = f"{file_path.replace('.xlsx', '')}_backup_{timestamp}.xlsx"
        shutil.copy2(file_path, backup_path)
        
        # 2. Proceed with deletion
        # Load without data_only=True to protect existing formulas
        wb = openpyxl.load_workbook(file_path)
        
        if sheet_name:
            if sheet_name not in wb.sheetnames:
                return f"ERROR: Sheet '{sheet_name}' not found. Available sheets: {', '.join(wb.sheetnames)}"
            sheet = wb[sheet_name]
        else:
            sheet = wb.active
            
        # Delete the row (shifts rows below it upwards)
        sheet.delete_rows(row_index)
        
        wb.save(file_path)
        
        return f"SUCCESS: Row {row_index} successfully deleted from '{sheet.title}'. \nSAFETY NOTE: A backup of the original file was saved as '{os.path.basename(backup_path)}'."

    except PermissionError:
        return "ERROR: Permission denied. Please make sure the Excel file is closed and not open in another program."
    except Exception as e:
        return f"ERROR occurred while deleting the row: {str(e)}"
    
@mcp.tool()
def delete_excel_column(file_path: str, column_index: int, sheet_name: str = None) -> str:
    """
    Deletes a specific column from an Excel (.xlsx) file based on its index.
    Existing columns to the right of it will be shifted left.
    
    SAFETY FEATURE: Automatically creates a backup copy of the file in the same directory 
    before performing the deletion, so no data is permanently lost if a mistake is made.
    
    IMPORTANT: 'column_index' is 1-based (1 = Column A, 2 = Column B, 3 = Column C, etc.).
    """
    if not os.path.exists(file_path):
        return f"ERROR: File not found at path: {file_path}"
    
    if not file_path.endswith('.xlsx'):
        return "ERROR: The provided file is not an Excel (.xlsx) format."

    if not isinstance(column_index, int) or column_index < 1:
         return "ERROR: 'column_index' must be an integer greater than or equal to 1."

    try:
        # 1. Create a safe backup before doing anything destructive
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_path = f"{file_path.replace('.xlsx', '')}_backup_{timestamp}.xlsx"
        shutil.copy2(file_path, backup_path)
        
        # 2. Proceed with deletion
        # Load without data_only=True to protect existing formulas
        wb = openpyxl.load_workbook(file_path)
        
        if sheet_name:
            if sheet_name not in wb.sheetnames:
                return f"ERROR: Sheet '{sheet_name}' not found. Available sheets: {', '.join(wb.sheetnames)}"
            sheet = wb[sheet_name]
        else:
            sheet = wb.active
            
        # Delete the column (shifts columns to the right leftwards)
        sheet.delete_cols(column_index)
        
        wb.save(file_path)
        
        return f"SUCCESS: Column {column_index} successfully deleted from '{sheet.title}'. \nSAFETY NOTE: A backup of the original file was saved as '{os.path.basename(backup_path)}'."

    except PermissionError:
        return "ERROR: Permission denied. Please make sure the Excel file is closed and not open in another program."
    except Exception as e:
        return f"ERROR occurred while deleting the column: {str(e)}"
    
@mcp.tool()
def format_excel_cells(
    file_path: str, 
    cell_range: str, 
    sheet_name: str = None,
    is_bold: bool = None,
    is_italic: bool = None,
    font_color_hex: str = None,
    bg_color_hex: str = None
) -> str:
    """
    Applies visual formatting to a specific cell (e.g., 'A1') or a range of cells (e.g., 'A1:D1').
    All formatting parameters are optional. Only the provided ones will be applied.
    
    IMPORTANT COLOR RULES: 'font_color_hex' and 'bg_color_hex' must be standard 6-character 
    hex codes WITHOUT the '#' symbol (e.g., 'FF0000' for red, '00FF00' for green, 'FFFF00' for yellow).
    """
    if not os.path.exists(file_path):
        return f"ERROR: File not found at path: {file_path}"
    
    if not file_path.endswith('.xlsx'):
        return "ERROR: The provided file is not an Excel (.xlsx) format."

    try:
        # Load without data_only=True to protect formulas
        wb = openpyxl.load_workbook(file_path)
        
        if sheet_name:
            if sheet_name not in wb.sheetnames:
                return f"ERROR: Sheet '{sheet_name}' not found. Available sheets: {', '.join(wb.sheetnames)}"
            sheet = wb[sheet_name]
        else:
            sheet = wb.active

        # Clean hex codes if the AI accidentally included the '#'
        if font_color_hex and font_color_hex.startswith('#'):
            font_color_hex = font_color_hex[1:]
        if bg_color_hex and bg_color_hex.startswith('#'):
            bg_color_hex = bg_color_hex[1:]

        # Get the cells to format
        try:
            target_cells = sheet[cell_range]
        except Exception as range_e:
            return f"ERROR: Invalid range format '{cell_range}'. Use 'A1' or 'A1:D1'. Details: {str(range_e)}"

        # Normalize to a tuple of tuples for uniform processing
        # If it's a single cell, target_cells is just a Cell object
        if not isinstance(target_cells, tuple):
            target_cells = ((target_cells,),)

        cells_formatted = 0
        for row in target_cells:
            for cell in row:
                # Apply Font changes (bold, italic, color)
                # We copy existing font properties to not overwrite everything blindly
                current_font = cell.font
                new_bold = is_bold if is_bold is not None else current_font.bold
                new_italic = is_italic if is_italic is not None else current_font.italic
                new_color = font_color_hex if font_color_hex else (current_font.color.rgb if current_font.color else None)
                
                # openpyxl expects colors in aRGB hex (8 chars) or standard RGB (6 chars)
                cell.font = Font(bold=new_bold, italic=new_italic, color=new_color)

                # Apply Background Color (PatternFill)
                if bg_color_hex:
                    cell.fill = PatternFill(start_color=bg_color_hex, end_color=bg_color_hex, fill_type="solid")
                
                cells_formatted += 1

        wb.save(file_path)
        
        # Build a summary of what was done
        actions = []
        if is_bold is not None: actions.append(f"Bold: {is_bold}")
        if is_italic is not None: actions.append(f"Italic: {is_italic}")
        if font_color_hex: actions.append(f"Font Color: {font_color_hex}")
        if bg_color_hex: actions.append(f"Background Color: {bg_color_hex}")
        
        return f"SUCCESS: Formatted {cells_formatted} cell(s) in range '{cell_range}' on sheet '{sheet.title}'. Applied: {', '.join(actions)}"

    except PermissionError:
        return "ERROR: Permission denied. Please make sure the Excel file is closed and not open in another program."
    except Exception as e:
        return f"ERROR occurred while formatting cells: {str(e)}"
    
@mcp.tool()
def create_excel_sheet(file_path: str, new_sheet_name: str) -> str:
    """
    Creates a new, empty worksheet (tab) in the specified Excel (.xlsx) file.
    Useful for creating spaces for new reports, summaries, or separated data.
    """
    if not os.path.exists(file_path):
        return f"ERROR: File not found at path: {file_path}"
    
    if not file_path.endswith('.xlsx'):
        return "ERROR: The provided file is not an Excel (.xlsx) format."

    if not new_sheet_name or not isinstance(new_sheet_name, str):
        return "ERROR: 'new_sheet_name' must be a valid string."

    try:
        # Load without data_only=True to protect existing formulas in other sheets
        wb = openpyxl.load_workbook(file_path)
        
        # Prevent creating a sheet with a name that already exists
        if new_sheet_name in wb.sheetnames:
            return f"ERROR: A sheet named '{new_sheet_name}' already exists in this file. Please choose a different name."
            
        # Create the new sheet
        new_sheet = wb.create_sheet(title=new_sheet_name)
        
        # Save the changes
        wb.save(file_path)
        
        return f"SUCCESS: A new empty sheet named '{new_sheet.title}' was successfully created in {os.path.basename(file_path)}."

    except PermissionError:
        return "ERROR: Permission denied. Please make sure the Excel file is closed and not open in another program."
    except Exception as e:
        return f"ERROR occurred while creating the new sheet: {str(e)}"

if __name__ == "__main__":
    mcp.run()