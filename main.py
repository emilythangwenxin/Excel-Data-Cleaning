import pandas as pd
from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.middleware.cors import CORSMiddleware

app = FastAPI(
    title="Excel Data Cleaning API",
    description="API for Excel data extraction and cleaning",
    version="1.0.0"
)

@app.get("/")
def home():
    return {"status": "OK"}

@app.get("/health")
def health_check():
    return {"status": "healthy"}

@app.post("/upload")
async def upload_excel(file: UploadFile = File(...)):
    df = pd.read_excel(file.file)
    rows, columns = df.shape
    return {
        "filename": file.filename,
        "rows": rows,
        "columns": columns,
        "message": "File uploaded successfully"
    }


