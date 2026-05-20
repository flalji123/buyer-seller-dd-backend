\
from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel
from pathlib import Path
from typing import Dict, Any
import json
import uuid
from datetime import datetime

from services.seller_dd_report import (
    parse_seller_form_text,
    generate_seller_dd_report_docx,
    analyse_submission,
)

app = FastAPI(
    title="Buyer-Seller Matching Algorithm API",
    description="Backend API for seller imports, DD reports and buyer-seller matching.",
    version="1.0.0",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=[
        "http://localhost:3000",
        "http://localhost:5173",
        "http://127.0.0.1:5500",
        "http://localhost:5500",
        "https://lankompetroleum.com",
        "https://sellerverification.lankompetroleum.com",
    ],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

BASE_DIR = Path(__file__).resolve().parent
SUBMISSIONS_DIR = BASE_DIR / "data" / "seller_submissions"
REPORTS_DIR = BASE_DIR / "generated_reports"

SUBMISSIONS_DIR.mkdir(parents=True, exist_ok=True)
REPORTS_DIR.mkdir(parents=True, exist_ok=True)

app.mount("/generated_reports", StaticFiles(directory=str(REPORTS_DIR)), name="generated_reports")


class SellerSubmissionImport(BaseModel):
    raw_text: str


class SellerSubmissionDirect(BaseModel):
    fields: Dict[str, Any]


def save_submission(fields: dict) -> dict:
    submission_id = str(uuid.uuid4())[:8]
    file_path = SUBMISSIONS_DIR / f"{submission_id}.json"

    payload = {
        "id": submission_id,
        "created_at": datetime.utcnow().isoformat(),
        "fields": fields,
    }

    with open(file_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, indent=2, ensure_ascii=False)

    return payload


def load_submission(submission_id: str) -> dict:
    file_path = SUBMISSIONS_DIR / f"{submission_id}.json"

    if not file_path.exists():
        raise HTTPException(status_code=404, detail="Seller submission not found")

    with open(file_path, "r", encoding="utf-8") as f:
        return json.load(f)


@app.get("/")
def root():
    return {
        "message": "Buyer-Seller Matching Algorithm backend is live",
        "status": "ok",
    }


@app.get("/health")
def health():
    return {
        "status": "ok",
        "service": "buyer-seller-matching-api",
    }


@app.post("/api/seller-submissions/import-email")
def import_seller_submission_from_email(payload: SellerSubmissionImport):
    fields = parse_seller_form_text(payload.raw_text)

    if not fields.get("Seller Company Name"):
        raise HTTPException(
            status_code=400,
            detail="Could not find Seller Company Name in pasted form notification.",
        )

    saved = save_submission(fields)
    analysis = analyse_submission(fields)

    return {
        "status": "success",
        "submission_id": saved["id"],
        "seller_name": fields.get("Seller Company Name"),
        "decision": analysis["decision"],
        "risk_level": analysis["risk_level"],
    }


@app.post("/api/seller-submissions")
def create_seller_submission(payload: SellerSubmissionDirect):
    saved = save_submission(payload.fields)
    analysis = analyse_submission(payload.fields)

    return {
        "status": "success",
        "submission_id": saved["id"],
        "decision": analysis["decision"],
        "risk_level": analysis["risk_level"],
    }


@app.get("/api/seller-submissions")
def list_seller_submissions():
    results = []

    for file_path in sorted(SUBMISSIONS_DIR.glob("*.json"), reverse=True):
        with open(file_path, "r", encoding="utf-8") as f:
            payload = json.load(f)

        fields = payload.get("fields", {})
        analysis = analyse_submission(fields)

        results.append({
            "id": payload.get("id"),
            "created_at": payload.get("created_at", ""),
            "seller_name": fields.get("Seller Company Name", "Unknown Seller"),
            "product": fields.get("Product Type", fields.get("Products Claimed", "")),
            "quantity": fields.get("Quantity Available Now", ""),
            "delivery_terms": fields.get("Delivery Terms", ""),
            "decision": analysis["decision"],
            "risk_level": analysis["risk_level"],
        })

    return {
        "status": "success",
        "items": results,
    }


@app.get("/api/seller-submissions/{submission_id}")
def get_seller_submission(submission_id: str):
    payload = load_submission(submission_id)
    analysis = analyse_submission(payload["fields"])

    return {
        "status": "success",
        "submission": payload,
        "analysis": analysis,
    }


@app.post("/api/seller-submissions/{submission_id}/generate-dd-report")
def generate_dd_report(submission_id: str):
    payload = load_submission(submission_id)
    fields = payload["fields"]

    result = generate_seller_dd_report_docx(fields, str(REPORTS_DIR))

    return {
        "status": "success",
        "submission_id": submission_id,
        "decision": result["decision"],
        "risk_level": result["risk_level"],
        "report_filename": result["filename"],
        "report_url": f"/generated_reports/{result['filename']}",
        "high_risks": result["high_risks"],
        "medium_risks": result["medium_risks"],
    }
