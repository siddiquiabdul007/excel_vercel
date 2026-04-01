from fastapi import FastAPI, File, UploadFile, Form
from fastapi.responses import Response, HTMLResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel
import io
import os
from .pdf_generator import excel_to_pdf

app = FastAPI()

# Mount the static directory to serve frontend files
app.mount("/public", StaticFiles(directory="public"), name="public")

@app.get("/", response_class=HTMLResponse)
async def read_root():
    with open("public/index.html", "r", encoding="utf-8") as f:
        return f.read()

@app.post("/api/convert")
async def convert_excel_to_pdf(
    file: UploadFile = File(...),
    author: str = Form("Frank Varnuska"),
    year: str = Form("2025")
):
    try:
        contents = await file.read()
        file_obj = io.BytesIO(contents)
        file_name = os.path.splitext(file.filename)[0]
        
        pdf_bytes = excel_to_pdf(file_obj, file_name, author, year)
        
        return Response(
            content=pdf_bytes,
            media_type="application/pdf",
            headers={
                "Content-Disposition": f'attachment; filename="{file_name}.pdf"'
            }
        )
    except Exception as e:
        return Response(content=str(e), status_code=500)

# Create public directory if it doesn't exist to prevent app crash on startup
if not os.path.exists("public"):
    os.makedirs("public")
