# Antigravity Office MCP

An official Model Context Protocol (MCP) server for Antigravity, adding native support for reading Microsoft Office documents and PDF files.

## Supported Formats
- **PDF** (`.pdf`): Extracts text perfectly using PyMuPDF.
- **Word** (`.docx`): Reads paragraph text natively.
- **Excel** (`.xlsx`, `.csv`): Parses tabular data into structured JSON for AI.
- **PowerPoint** (`.pptx`): Reads slides and shape text.

## Installation

1. Clone the repository:
```bash
git clone https://github.com/YourUsername/antigravity-office-mcp.git
cd antigravity-office-mcp
```

2. Install dependencies:
```bash
pip install -r requirements.txt
```

## Running the Server

Run the MCP server directly using fastmcp:
```bash
fastmcp run server.py
```

## Adding to Antigravity (Claude Desktop / AI Proxy)

Add this to your MCP settings configuration (`mcp.json` or `claude_desktop_config.json`):

```json
{
  "mcpServers": {
    "antigravity-office": {
      "command": "python",
      "args": [
        "/path/to/antigravity-office-mcp/server.py"
      ]
    }
  }
}
```
