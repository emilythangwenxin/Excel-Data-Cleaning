import pandas as pd
import os
import tempfile

from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.middleware.cors import CORSMiddleware

from scripts.script1_extract import process_extraction

app = FastAPI(
    title="Excel Data Cleaning API",
    description="API for Excel data extraction and cleaning",
    version="1.0.0"
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["http://localhost:4200"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

@app.get("/")
def home():
    return {"status": "OK"}

@app.get("/health")
def health_check():
    return {"status": "healthy"}

@app.post("/upload")
async def upload_excel(
    file: UploadFile = File(...),
    sheet_name: str = Form(...),
    name_column: str = Form(...),
    separator: str = Form("/")
    ):

        if not file.filename.lower().endswith(".xlsx"):
             raise HTTPException(
                  status_code=400,
                  detail="Only .xlsx files are supported."
             )

        with tempfile.TemporaryDirectory() as temp_dir:
             input_file = os.path.join(temp_dir, file.filename)
             output_folder = os.path.join(temp_dir, "outputs")
             
             with open(input_file, "wb") as f:
                  f.write(await file.read())
                  
            
             try:
                  result = process_extraction(
                       input_file=input_file,
                       output_folder=output_folder,
                       sheet_name=sheet_name,
                       name_column=name_column,
                       separator=separator
                  )

                  return {
                       "filename": file.filename,
                       "total_names": result["total_names"],
                       "unique_spellings": result["unique_spellings"],
                       "message": "Excel extraction completed successfully"
                  }

             except Exception as e:
                  raise HTTPException(
                       status_code=400,
                       detail=str(e)
                  )
                  



