from fastmcp import FastMCP
import openpyxl
import os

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

if __name__ == "__main__":
    mcp.run()