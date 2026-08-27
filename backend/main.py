from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from pydantic import BaseModel
import subprocess
import tempfile
import os
import shutil
import zipfile
from docx import Document
import re

app = FastAPI(title="Markdown to Word Converter")

# Enable CORS for frontend
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

class PlaceholderExtraction(BaseModel):
    placeholders: list[str]

def extract_placeholders_from_docx(template_path: str) -> list[str]:
    """Extract placeholders from DOCX template"""
    try:
        doc = Document(template_path)
        placeholders = set()
        
        # Search in paragraphs
        for para in doc.paragraphs:
            matches = re.findall(r'\{\{([^}]+)\}\}', para.text)
            placeholders.update(matches)
        
        # Search in tables
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    matches = re.findall(r'\{\{([^}]+)\}\}', cell.text)
                    placeholders.update(matches)
        
        return sorted(list(placeholders))
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Error extracting placeholders: {str(e)}")

def replace_placeholders_in_docx(template_path: str, output_path: str, replacements: dict):
    """Replace placeholders in DOCX template"""
    try:
        doc = Document(template_path)
        
        # Replace in paragraphs
        for para in doc.paragraphs:
            for key, value in replacements.items():
                if f'{{{{{key}}}}}' in para.text:
                    para.text = para.text.replace(f'{{{{{key}}}}}', str(value))
        
        # Replace in tables
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for key, value in replacements.items():
                        if f'{{{{{key}}}}}' in cell.text:
                            cell.text = cell.text.replace(f'{{{{{key}}}}}', str(value))
        
        doc.save(output_path)
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Error replacing placeholders: {str(e)}")

@app.post("/api/extract-placeholders")
async def extract_placeholders(template: UploadFile = File(...)):
    """Extract placeholders from uploaded DOCX template"""
    if not template.filename.endswith('.docx'):
        raise HTTPException(status_code=400, detail="Template must be a .docx file")
    
    with tempfile.NamedTemporaryFile(delete=False, suffix='.docx') as tmp:
        content = await template.read()
        tmp.write(content)
        tmp_path = tmp.name
    
    try:
        placeholders = extract_placeholders_from_docx(tmp_path)
        return {"placeholders": placeholders}
    finally:
        os.unlink(tmp_path)

@app.post("/api/convert")
async def convert_markdown_to_word(
    markdown: UploadFile = File(...),
    template: UploadFile = File(...),
    replacements: str = Form("{}")
):
    """Convert Markdown to Word using a template with placeholder replacement"""
    import json
    import shutil
    
    if not markdown.filename.endswith('.md'):
        raise HTTPException(status_code=400, detail="Input must be a .md file")
    
    if not template.filename.endswith('.docx'):
        raise HTTPException(status_code=400, detail="Template must be a .docx file")
    
    try:
        replacement_dict = json.loads(replacements)
    except json.JSONDecodeError:
        raise HTTPException(status_code=400, detail="Invalid JSON for replacements")
    
    tmpdir = tempfile.mkdtemp()
    final_output = None
    try:
        # Save uploaded files
        markdown_path = os.path.join(tmpdir, "input.md")
        template_path = os.path.join(tmpdir, "template.docx")
        intermediate_path = os.path.join(tmpdir, "intermediate.docx")
        output_path = os.path.join(tmpdir, "output.docx")
        
        # Write markdown file
        md_content = await markdown.read()
        with open(markdown_path, 'wb') as f:
            f.write(md_content)
        
        # Write template file
        tmpl_content = await template.read()
        with open(template_path, 'wb') as f:
            f.write(tmpl_content)
        
        # Convert markdown to DOCX using pandoc
        result = subprocess.run(
            ['pandoc', markdown_path, '-o', intermediate_path],
            capture_output=True,
            text=True
        )
        
        if result.returncode != 0:
            raise HTTPException(status_code=400, detail=f"Pandoc error: {result.stderr}")
        
        # Load both documents
        template_doc = Document(template_path)
        markdown_doc = Document(intermediate_path)
        
        # Add markdown content to template (without style to avoid issues)
        for para in markdown_doc.paragraphs:
            if para.text.strip():  # Only add non-empty paragraphs
                template_doc.add_paragraph(para.text)
        
        # Replace placeholders in the merged document
        for para in template_doc.paragraphs:
            for key, value in replacement_dict.items():
                if f'{{{{{key}}}}}' in para.text:
                    para.text = para.text.replace(f'{{{{{key}}}}}', str(value))
        
        for table in template_doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for key, value in replacement_dict.items():
                        if f'{{{{{key}}}}}' in cell.text:
                            cell.text = cell.text.replace(f'{{{{{key}}}}}', str(value))
        
        template_doc.save(output_path)
        
        # Create a persistent temp file that won't be deleted immediately
        final_output = tempfile.NamedTemporaryFile(delete=False, suffix='.docx')
        shutil.copy2(output_path, final_output.name)
        final_output.close()
        
        # Return the file
        filename = os.path.splitext(markdown.filename)[0] + '.docx'
        
        return FileResponse(
            final_output.name,
            media_type='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            filename=filename,
            background=BackgroundTask(os.unlink, final_output.name)
        )
        
    except subprocess.CalledProcessError as e:
        if final_output and os.path.exists(final_output.name):
            os.unlink(final_output.name)
        raise HTTPException(status_code=500, detail=f"Conversion failed: {str(e)}")
    finally:
        # Clean up temp directory
        if os.path.exists(tmpdir):
            shutil.rmtree(tmpdir)

@app.get("/api/health")
async def health_check():
    return {"status": "ok"}

if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)
