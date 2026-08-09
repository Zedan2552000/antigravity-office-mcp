import os
import json
from mcp.server.fastmcp import FastMCP
import fitz  # PyMuPDF
import docx
import pandas as pd
from pptx import Presentation

# Initialize FastMCP Server
mcp = FastMCP("Antigravity-Office-MCP", description="Antigravity Document Processing for Word, Excel, PDF, and PowerPoint")

@mcp.tool()
def extract_pdf_text(file_path: str) -> str:
    """Extracts text from a PDF document."""
    if not os.path.exists(file_path):
        return f"Error: File not found at {file_path}"
    
    try:
        doc = fitz.open(file_path)
        text = ""
        for page in doc:
            text += page.get_text()
        return text
    except Exception as e:
        return f"Error reading PDF: {str(e)}"

@mcp.tool()
def read_word_document(file_path: str) -> str:
    """Reads all text paragraphs from a Microsoft Word (.docx) document."""
    if not os.path.exists(file_path):
        return f"Error: File not found at {file_path}"
    
    try:
        doc = docx.Document(file_path)
        text = [para.text for para in doc.paragraphs if para.text.strip()]
        return "\n".join(text)
    except Exception as e:
        return f"Error reading Word document: {str(e)}"

@mcp.tool()
def read_excel_spreadsheet(file_path: str, sheet_name: str = None) -> str:
    """Reads data from a Microsoft Excel (.xlsx, .csv) file and returns it as a JSON string."""
    if not os.path.exists(file_path):
        return f"Error: File not found at {file_path}"
    
    try:
        if file_path.endswith('.csv'):
            df = pd.read_csv(file_path)
        else:
            df = pd.read_excel(file_path, sheet_name=sheet_name)
        
        # Convert to JSON for structured parsing by LLM
        return df.to_json(orient="records")
    except Exception as e:
        return f"Error reading Excel file: {str(e)}"

@mcp.tool()
def read_powerpoint_presentation(file_path: str) -> str:
    """Extracts text from all slides in a Microsoft PowerPoint (.pptx) presentation."""
    if not os.path.exists(file_path):
        return f"Error: File not found at {file_path}"
    
    try:
        prs = Presentation(file_path)
        text_content = []
        
        for i, slide in enumerate(prs.slides):
            slide_text = [f"--- Slide {i+1} ---"]
            for shape in slide.shapes:
                if hasattr(shape, "text") and shape.text.strip():
                    slide_text.append(shape.text)
            text_content.append("\n".join(slide_text))
            
        return "\n\n".join(text_content)
    except Exception as e:
        return f"Error reading PowerPoint: {str(e)}"

if __name__ == "__main__":
    mcp.run()
