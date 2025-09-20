from typing import Optional, Dict
from pathlib import Path

from fastapi import FastAPI, HTTPException, Depends, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import HTMLResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from pydantic import BaseModel
from sqlalchemy.orm import Session

# search utilities from s.py
from s import search_disease, read_excel_smart, prepare_merged

# DB helpers
from db import init_db, get_db, LookupLog

# Dataset paths
SIDDHA_PATH = Path(r"C:\Users\ayush\Downloads\NATIONAL SIDDHA MORBIDITY CODES.xls")
UNANI_PATH  = Path(r"C:\Users\ayush\Downloads\NATIONAL UNANI MORBIDITY CODES.xls")
MERGED_PATH = Path(r"C:\Users\ayush\Downloads\merged_dataset.xlsx")

# Load datasets at startup
siddha_df = read_excel_smart(SIDDHA_PATH)
unani_df  = read_excel_smart(UNANI_PATH)
merged_df = prepare_merged(read_excel_smart(MERGED_PATH))

app = FastAPI(title="AYUSH Lookup API")

# CORS middleware
app.add_middleware(
    CORSMiddleware,
    allow_origins=[
        "http://localhost:3000", "http://127.0.0.1:3000",
        "http://localhost:8000", "http://127.0.0.1:8000",
        "http://localhost", "http://127.0.0.1"
    ],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Templates setup
templates = Jinja2Templates(directory="templates")

# Serve static files (CSS, JS, etc.)
app.mount("/static", StaticFiles(directory="templates"), name="static")

@app.on_event("startup")
def on_startup():
    init_db()

class LookupRequest(BaseModel):
    patient_id: Optional[str] = None
    disease_text: str
    fuzzy_threshold: int = 85
    fuzzy_top_k: int = 5

class LookupResponse(BaseModel):
    patient_id: Optional[str] = None
    result: Dict

# Frontend routes
@app.get("/", response_class=HTMLResponse)
def root(request: Request):
    return templates.TemplateResponse("login.html", {"request": request})

@app.get("/login", response_class=HTMLResponse) 
def login_page(request: Request):
    return templates.TemplateResponse("login.html", {"request": request})

@app.get("/login.html", response_class=HTMLResponse)
def login_html(request: Request):
    return templates.TemplateResponse("login.html", {"request": request})

@app.get("/index.html", response_class=HTMLResponse)
def index_page(request: Request):
    return templates.TemplateResponse("index.html", {"request": request})

@app.get("/result", response_class=HTMLResponse)
def result_page(request: Request):
    return templates.TemplateResponse("result.html", {"request": request})

@app.get("/result.html", response_class=HTMLResponse)
def result_html(request: Request):
    return templates.TemplateResponse("result.html", {"request": request})
@app.get("/shop", response_class=HTMLResponse)
def shop_page(request: Request):
    return templates.TemplateResponse("shop.html", {"request": request})

@app.get("/shop.html", response_class=HTMLResponse)  # Alternative route
def shop_html(request: Request):
    return templates.TemplateResponse("shop.html", {"request": request})


# API routes
@app.get("/status")
def status():
    return {"ok": True}

@app.post("/lookup", response_model=LookupResponse)
def lookup(req: LookupRequest, db: Session = Depends(get_db)):
    text = (req.disease_text or "").strip()
    if not text:
        raise HTTPException(status_code=400, detail="disease_text is required")

    out = search_disease(
        text,
        siddha_df=siddha_df,
        unani_df=unani_df,
        merged_df=merged_df,
        fuzzy_top_k=req.fuzzy_top_k,
        fuzzy_threshold=req.fuzzy_threshold,
    )

    # Persist lookup
    db.add(LookupLog(patient_id=req.patient_id, disease_text=text, result_json=out))
    db.commit()

    return {"patient_id": req.patient_id, "result": out}
