from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.responses import FileResponse
from fastapi.middleware.cors import CORSMiddleware
import os
import sys
import shutil
import subprocess
import platform
import gc
import csv

# Heavy files-ku Python-oda field size limit-ah perusaakuroom
csv.field_size_limit(sys.maxsize)

from pdf2docx import Converter

try:
    from docx import Document
    from docx.shared import Pt, RGBColor, Inches
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False
    print("[WARNING] python-docx not installed. Install with: pip install python-docx")

try:
    from reportlab.lib.pagesizes import letter, A4
    from reportlab.pdfgen import canvas
    from reportlab.lib.units import inch
    REPORTLAB_AVAILABLE = True
except ImportError:
    REPORTLAB_AVAILABLE = False
    print("[WARNING] reportlab not installed. Install with: pip install reportlab")

app = FastAPI()

# Frontend kooda easy-ah connect aaga CORS block-ah remove panrom
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

UPLOAD_DIR = "temp_files"
os.makedirs(UPLOAD_DIR, exist_ok=True)

# Maximum file size: 50MB
MAX_FILE_SIZE = 50 * 1024 * 1024  # 50MB in bytes

def find_libreoffice():
    """Find LibreOffice installation path on Windows"""
    possible_paths = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        r"C:\Users\{}\AppData\Local\Programs\LibreOffice\program\soffice.exe".format(os.getenv("USERNAME")),
    ]
    
    print("[DEBUG] Searching for LibreOffice...")
    for path in possible_paths:
        print(f"[DEBUG] Checking: {path}")
        if os.path.exists(path):
            print(f"[DEBUG] Found LibreOffice at: {path}")
            return path
    
    # Try to find via PATH
    print("[DEBUG] Trying to find via PATH...")
    result = shutil.which("soffice")
    if result:
        print(f"[DEBUG] Found via PATH: {result}")
        return result
    
    print("[DEBUG] LibreOffice NOT found!")
    return None

def convert_docx_to_pdf_libreoffice(input_path: str, output_dir: str) -> str:
    """
    Convert DOCX to PDF using LibreOffice CLI
    Returns the path to the converted PDF file
    """
    print(f"[DEBUG] Starting DOCX to PDF conversion: {input_path}")
    libreoffice_path = find_libreoffice()
    
    if not libreoffice_path:
        raise Exception(
            "LibreOffice not found. Please install LibreOffice from https://www.libreoffice.org/. "
            "LibreOffice is required for reliable large file conversion (up to 50MB)."
        )
    
    try:
        # Use LibreOffice headless mode to convert DOCX to PDF
        # --headless: Run in headless mode (no GUI)
        # --convert-to: Convert to PDF format
        # --outdir: Output directory for converted file
        command = [
            libreoffice_path,
            "--headless",
            "--convert-to", "pdf",
            "--outdir", output_dir,
            input_path
        ]
        
        print(f"[DEBUG] Running command: {' '.join(command)}")
        
        # Run the conversion with a timeout of 120 seconds (2 minutes)
        result = subprocess.run(
            command,
            capture_output=True,
            text=True,
            timeout=120
        )
        
        print(f"[DEBUG] LibreOffice exit code: {result.returncode}")
        print(f"[DEBUG] STDOUT: {result.stdout}")
        print(f"[DEBUG] STDERR: {result.stderr}")
        
        if result.returncode != 0:
            error_msg = result.stderr or result.stdout or "Unknown error"
            raise Exception(f"LibreOffice conversion failed: {error_msg}")
        
        # Get the output PDF filename
        base_name = os.path.splitext(os.path.basename(input_path))[0]
        output_pdf = os.path.join(output_dir, f"{base_name}.pdf")
        
        print(f"[DEBUG] Looking for output at: {output_pdf}")
        
        # Verify the output file exists
        if not os.path.exists(output_pdf):
            print(f"[DEBUG] Output file NOT found. Files in {output_dir}:")
            for file in os.listdir(output_dir):
                print(f"  - {file}")
            raise Exception(f"LibreOffice did not create output PDF at {output_pdf}")
        
        print(f"[DEBUG] Output file created successfully: {output_pdf}")
        return output_pdf
        
    except subprocess.TimeoutExpired:
        print("[DEBUG] LibreOffice conversion timed out")
        raise Exception("LibreOffice conversion timed out. File may be too large or complex.")
    except Exception as e:
        print(f"[DEBUG] Error during conversion: {str(e)}")
        raise Exception(f"LibreOffice conversion error: {str(e)}")


def convert_docx_to_pdf_python(input_path: str, output_dir: str) -> str:
    """
    Fallback: Convert DOCX to PDF using pure Python (python-docx + reportlab)
    This doesn't require LibreOffice or any external software
    """
    print(f"[DEBUG] Starting pure Python DOCX to PDF conversion: {input_path}")
    
    if not DOCX_AVAILABLE or not REPORTLAB_AVAILABLE:
        raise Exception(
            "Required Python libraries not installed. Run:\n"
            "pip install python-docx reportlab"
        )
    
    try:
        # Load the DOCX file
        print("[DEBUG] Loading DOCX document...")
        doc = Document(input_path)
        
        # Create PDF
        base_name = os.path.splitext(os.path.basename(input_path))[0]
        output_pdf = os.path.join(output_dir, f"{base_name}.pdf")
        
        print(f"[DEBUG] Creating PDF at: {output_pdf}")
        c = canvas.Canvas(output_pdf, pagesize=letter)
        c.setFont("Helvetica", 11)
        
        # Margins
        margin = 0.5 * inch
        page_width, page_height = letter
        text_width = page_width - (2 * margin)
        y_position = page_height - margin
        line_height = 14
        
        # Extract text and paragraphs
        print("[DEBUG] Extracting text from document...")
        total_paragraphs = len(doc.paragraphs)
        for para_index, paragraph in enumerate(doc.paragraphs):
            if para_index % 50 == 0:
                print(f"[DEBUG] Processing paragraph {para_index}/{total_paragraphs}")
            
            text = paragraph.text.strip()
            if not text:
                y_position -= line_height * 0.5
                continue
            
            # Handle font size from style
            font_size = 11
            if paragraph.style.font.size:
                font_size = paragraph.style.font.size.pt
            
            # Set font
            c.setFont("Helvetica", font_size)
            
            # Word wrap text
            from textwrap import wrap
            max_chars = int(text_width / (font_size * 0.6))  # Approximate chars per line
            wrapped_lines = wrap(text, width=max_chars)
            
            for line in wrapped_lines:
                if y_position < margin:
                    c.showPage()
                    y_position = page_height - margin
                    c.setFont("Helvetica", font_size)
                
                c.drawString(margin, y_position, line)
                y_position -= line_height
        
        # Handle tables
        print("[DEBUG] Processing tables...")
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    cell_text = cell.text.strip()
                    if cell_text:
                        if y_position < margin:
                            c.showPage()
                            y_position = page_height - margin
                        
                        c.setFont("Helvetica", 9)
                        wrapped = wrap(cell_text, width=int(text_width / 5.4))
                        for line in wrapped:
                            if y_position < margin:
                                c.showPage()
                                y_position = page_height - margin
                            c.drawString(margin + 0.1 * inch, y_position, line)
                            y_position -= line_height * 0.8
                
                y_position -= line_height * 0.5
        
        # Save PDF
        print("[DEBUG] Saving PDF...")
        c.save()
        
        if not os.path.exists(output_pdf):
            raise Exception(f"Failed to create PDF at {output_pdf}")
        
        print(f"[DEBUG] PDF created successfully: {output_pdf}")
        return output_pdf
        
    except Exception as e:
        print(f"[DEBUG] Pure Python conversion error: {str(e)}")
        raise Exception(f"Pure Python conversion error: {str(e)}")

@app.post("/convert")
async def convert_file(file: UploadFile = File(...), type: str = Form(...)):
    """
    Convert between PDF and DOCX formats
    - pdf2doc: PDF to DOCX (uses pdf2docx)
    - doc2pdf: DOCX to PDF (uses LibreOffice for large file support)
    """
    
    # Validate file size
    file_content = await file.read()
    file_size = len(file_content)
    
    if file_size > MAX_FILE_SIZE:
        raise HTTPException(
            status_code=413, 
            detail=f"File size ({file_size / 1024 / 1024:.2f}MB) exceeds maximum allowed size (50MB)"
        )
    
    if file_size == 0:
        raise HTTPException(status_code=400, detail="Empty file uploaded")
    
    # 1. User anupra file-ah temporary-ah save panrom
    input_path = os.path.join(UPLOAD_DIR, file.filename)
    try:
        with open(input_path, "wb") as f:
            f.write(file_content)
        
        file_name, file_ext = os.path.splitext(file.filename)
        
        # 2. PDF to Word Conversion (Optimized for Heavy Files)
        if type == "pdf2doc":
            if not file_ext.lower() == ".pdf":
                raise HTTPException(status_code=400, detail="File must be a PDF for pdf2doc conversion")
            
            output_filename = f"{file_name}.docx"
            output_path = os.path.join(UPLOAD_DIR, output_filename)
            
            try:
                cv = Converter(input_path)
                # Mella mella convert panni memory-ah save pannum
                cv.convert(output_path, start=0, end=None, cpu_count=2)
                cv.close()
                
                # Force garbage collection to free memory
                gc.collect()
                
                if not os.path.exists(output_path):
                    raise Exception("PDF to DOCX conversion failed - no output file created")
                
                return FileResponse(
                    output_path,
                    media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    filename=output_filename
                )
            except Exception as e:
                raise HTTPException(
                    status_code=500,
                    detail=f"PDF to DOCX conversion failed: {str(e)}"
                )
        
        # 3. Word to PDF Conversion (LibreOffice for large file support)
        elif type == "doc2pdf":
            if not file_ext.lower() == ".docx":
                raise HTTPException(status_code=400, detail="File must be a DOCX for doc2pdf conversion")
            
            try:
                print("[DEBUG] Attempting LibreOffice conversion first...")
                # Try LibreOffice first
                try:
                    output_pdf = convert_docx_to_pdf_libreoffice(input_path, UPLOAD_DIR)
                except Exception as libreoffice_error:
                    print(f"[DEBUG] LibreOffice failed: {libreoffice_error}")
                    print("[DEBUG] Falling back to pure Python conversion...")
                    # Fallback to pure Python
                    output_pdf = convert_docx_to_pdf_python(input_path, UPLOAD_DIR)
                
                # Force garbage collection to free memory
                gc.collect()
                
                output_filename = os.path.basename(output_pdf)
                
                return FileResponse(
                    output_pdf,
                    media_type="application/pdf",
                    filename=output_filename
                )
            except Exception as e:
                raise HTTPException(
                    status_code=500,
                    detail=f"DOCX to PDF conversion failed: {str(e)}"
                )
        
        else:
            raise HTTPException(
                status_code=400,
                detail="Invalid conversion type. Use 'pdf2doc' or 'doc2pdf'"
            )
    
    except HTTPException:
        raise
    except Exception as e:
        print(f"Unexpected error: {e}")
        raise HTTPException(status_code=500, detail=f"Conversion failed: {str(e)}")
    
    finally:
        # Cleanup: Delete input file after conversion
        if os.path.exists(input_path):
            try:
                os.remove(input_path)
            except Exception as e:
                print(f"Warning: Could not delete temp input file {input_path}: {e}")