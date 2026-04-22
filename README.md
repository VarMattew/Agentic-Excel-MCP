# Agentic Excel MCP Server

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://github.com/VarMattew/Agentic-Excel-MCP?tab=MIT-1-ov-file)
[![Python: 3.10+](https://img.shields.io/badge/python-3.10+-blue.svg)](https://www.python.org/downloads/)
[![MCP: FastMCP](https://img.shields.io/badge/MCP-FastMCP-green.svg)](https://github.com/jlowin/fastmcp)

A robust, memory-efficient Model Context Protocol (MCP) server that empowers LLMs to interact with local Excel (.xlsx) files. Designed for **agentic workflows**, it features smart search, targeted range reading, and safety-first modifications with automatic backups.

## Key Features

- **Smart Search:** Find cell coordinates without reading the whole file.
- **Memory Protection:** Truncates large tables to prevent LLM context overflow.
- **Safety First:** Automatic `.xlsx` backups before any row or column deletion.
- **Rich Formatting:** Bold, italic, and color styling for cells and ranges.
- **Agent-Optimized:** Built with `FastMCP` for seamless integration with Claude Desktop and other MCP clients.

## Installation

1. **Clone the repository:**
   ```bash
   git clone [https://github.com/your-username/agentic-excel-mcp.git](https://github.com/your-username/agentic-excel-mcp.git)
   cd agentic-excel-mcp
   ```

2. **Install dependencies:**
   ```bash
   pip install -r requirements.txt
   ```

## Usage (MCP Configuration)

To use this with LM Studio or any MCP-compatible client, add the following to your `mcp.json` configuration file:
```json
{
  "mcpServers": {
    "excel-manager": {
      "command": "python",
      "args": ["C:/path/to/your/project/server.py"]
    }
  }
}
```
*Note: Ensure you provide the absolute path to your server.py file.*

## Available Tools
- list_excel_sheets: Lists all tabs in a file.
- read_excel: Reads a full sheet as a Markdown table.
- read_excel_range: Targeted reading (e.g., "A1:C10") for large files.
- search_in_excel: Finds specific terms and returns coordinates.
- append_row_to_excel: Adds a new row of data.
- insert_column_to_excel: Inserts a new column at a specific index.
- update_excel_cell: Updates a single cell value.
- format_excel_cells: Styles cells (Bold, Color, Background).
- delete_excel_row / column: Safely removes data with auto-backup.
- create_excel_sheet: Adds a new worksheet.

## Development & Extension
This project is built using [FastMCP](https://github.com/PrefectHQ/fastmcp). To add new features:
1. Add a new tool: Use the @mcp.tool() decorator.
2. Handle Formulas: Remember that data_only=True in openpyxl is for reading results. Do not use it when saving if you want to keep Excel formulas intact.
3. Safety: Always implement PermissionError handling to account for files being open in Excel.

## License
This project is licensed under the MIT License. See the LICENSE file for details.