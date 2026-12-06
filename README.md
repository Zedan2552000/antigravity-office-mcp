# Antigravity Engineering & Office MCP Server (`v1.1.0`)

An open-source, **MIT-licensed** Model Context Protocol (MCP) server built with `FastMCP` that connects AI coding agents (**Claude Code**, **Claude Desktop**, and any MCP-compatible host) to **24 tools** spanning industrial engineering CAD/DAQ suites, live Windows COM automation, and offline technical document parsing.

---

## Architecture

```mermaid
flowchart LR
    Agent["AI Coding Agent<br/>(Claude Code / Claude Desktop / MCP Host)"] <-->|stdio MCP| Server["FastMCP Server<br/>Engineering-Office-MCP (24 Tools)"]
    Server --> Desktop["Desktop & Window Control<br/>(Win32 GUI / mss)"]
    Server --> LabVIEW["NI LabVIEW VI Server & CLI<br/>(VIs, Controls, QuickDrop, Capture)"]
    Server --> CAD["CAD & Technical Compute<br/>(AutoCAD, SolidWorks, MATLAB)"]
    Server --> OfficeLive["MS Office Live COM<br/>(Word & Excel Active Docs)"]
    Server --> Docs["Offline Document Parsers<br/>(PDF, DOCX, XLSX, CSV, PPTX)"]
```

---

## Complete Tool Catalog (24 Tools)

### 1. Desktop & Window Control (2 Tools)
| Tool | Description |
|---|---|
| `desktop_context_check` | Inspect active Win32 Window Station, Desktop, monitor geometry, and visible top-level windows. |
| `focus_window` | Restore and bring any visible window matching `title_substring` to the foreground. |

### 2. NI LabVIEW VI Server, CLI & QuickDrop Automation (10 Tools)
| Tool | Description |
|---|---|
| `labview_status` | Query LabVIEW COM status, version, VI Server port, and loaded VIs in memory. |
| `labview_open_vi` | Open a `.vi` Front Panel cleanly and bring its window into focus. |
| `labview_list_controls` | Parse exported VI strings and return every Front Panel control/indicator with live values. |
| `labview_get_control` | Read the current value of a named Front Panel control or indicator. |
| `labview_set_control` | Write a typed JSON or string value to a Front Panel control and verify the update. |
| `labview_run_vi` | Trigger asynchronous or blocking execution of a top-level VI. |
| `labview_abort_vi` | Abort a running VI and optionally reinitialize all controls to default values. |
| `labview_capture_vi_window` | Focus a VI Front Panel window and save a screenshot PNG for visual inspection. |
| `labview_cli_op` | Invoke `LabVIEWCLI.exe` operations (`RunVI`, `MassCompile`, `RunVIAnalyzer`, `CloseLabVIEW`). |
| `labview_quickdrop_sequence` | Execute GUI Quick Drop shortcuts, clicks, drags, and hotkeys in an active LabVIEW window. |

### 3. AutoCAD Live Automation (2 Tools)
| Tool | Description |
|---|---|
| `autocad_status` | Connect to active AutoCAD COM session and inspect document + model-space entity count. |
| `autocad_send_command` | Dispatch live AutoCAD command strings directly to the active drawing prompt. |

### 4. Microsoft Office Live COM Automation (3 Tools)
| Tool | Description |
|---|---|
| `office_live_status` | Enumerate currently open Excel workbooks, Word documents, and PowerPoint decks. |
| `excel_live_write` | Write typed values live into any cell of an open Excel workbook. |
| `word_live_insert` | Insert formatted text into an active Microsoft Word document on screen. |

### 5. SolidWorks & MATLAB Engineering Bridges (3 Tools)
| Tool | Description |
|---|---|
| `solidworks_status` | Verify SolidWorks COM server reachability. |
| `solidworks_new_part` | Create a new 3D SolidWorks Part document programmatically. |
| `matlab_eval` | Connect to or launch a MATLAB Engine session and evaluate expressions/scripts. |

### 6. Offline Document & Spreadsheet Parsers (4 Tools)
| Tool | Description |
|---|---|
| `extract_pdf_text` | Extract full text across all pages of a PDF file via PyMuPDF. |
| `read_word_document` | Extract structured non-empty paragraphs from `.docx` files. |
| `read_excel_spreadsheet` | Parse `.xlsx` sheets or `.csv` files into structured JSON records. |
| `read_powerpoint_presentation` | Extract slide-by-slide text from `.pptx` decks. |

---

## Installation & Configuration

### Quick Install
```bash
git clone https://github.com/Zedan2552000/antigravity-office-mcp.git
cd antigravity-office-mcp
pip install -e ".[all]"
```

Optional environment variables for LabVIEW installations in custom paths:
- `LABVIEW_EXE`: Path to `LabVIEW.exe` (defaults to `C:\Program Files (x86)\National Instruments\LabVIEW 2018\LabVIEW.exe`)
- `LABVIEW_CLI`: Path to `LabVIEWCLI.exe` (defaults to `C:\Program Files (x86)\National Instruments\Shared\LabVIEW CLI\LabVIEWCLI.exe`)

### Claude Code
```bash
claude mcp add engineering-office-mcp -- python /path/to/antigravity-office-mcp/server.py
```

### Claude Desktop (`claude_desktop_config.json`)
```json
{
  "mcpServers": {
    "engineering-office-mcp": {
      "command": "python",
      "args": ["C:/path/to/antigravity-office-mcp/server.py"],
      "env": {
        "LABVIEW_EXE": "C:\\Program Files (x86)\\National Instruments\\LabVIEW 2018\\LabVIEW.exe"
      }
    }
  }
}
```

---

## Use Cases in Mechatronics & Engineering Instruction
- **Data Acquisition (DAQ) Labs:** Programmatically toggle LabVIEW VI controls, trigger runs, read sensor indicators, and verify Front Panel states during live instrumentation sessions.
- **CAD & Parametric Design:** Drive live AutoCAD drawing commands or initialize SolidWorks part geometry directly from parametric calculations.
- **Technical Reporting & Lab Sheets:** Extract specifications from PDF lab sheets and stream results into active Word reports or Excel test matrices.

---

## License
Released under the [MIT License](LICENSE) — Copyright (c) 2026 Mohamed Ahmed Zedan.
