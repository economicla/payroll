"""
Birleşik servis: PDF/PNG → vLLM görsel OCR → metin + bordro alan çıkarımı (+ isteğe Excel).

Çalıştırma (bu dosya ile `payroll_bordro_extract.py` aynı klasörde olmalı):

  export VLLM_URL=http://.../v1/chat/completions
  export MODEL_NAME=Qwen/...
  python payroll_ocr_app.py

Ortam: VLLM_URL, MODEL_NAME, HOST, PORT, PDF_DIR, IMG_DIR,
OCR_PROMPT (tek satır kısa metin) veya OCR_PROMPT_FILE (tam prompt dosyası).
"""

from __future__ import annotations

import base64
import os
import traceback
from datetime import datetime
from io import BytesIO
from pathlib import Path

import fitz
import requests
from flask import Flask, jsonify, request, send_file

from payroll_bordro_extract import extract_payroll_fields, records_to_excel_bytes

app = Flask(__name__)

PDF_DIR = Path(os.environ.get("PDF_DIR", "pdf_files"))
IMG_DIR = Path(os.environ.get("IMG_DIR", "pdf_images"))
PDF_DIR.mkdir(exist_ok=True)
IMG_DIR.mkdir(exist_ok=True)

VLLM_URL = os.environ.get(
    "VLLM_URL",
    "http://127.0.0.1:8000/v1/chat/completions",
)
MODEL_NAME = os.environ.get("MODEL_NAME", "Qwen/Qwen3.6-35B-A3B-FP8")

DEFAULT_OCR_PROMPT = """
Bu görsel bir Resmi Gazete veya resmi belge sayfasıdır.

Kurallar:

-SADECE metni çıkar

- Açıklama yapma

- Maddeleme yapma

-Yorum yapma

- "The user wants..." gibi ifadeler yazma

-<think> veya reasoning üretme

Sadece görselde yazan metni aynen döndür.

""".strip()

# OCR sonrası model "think" artıkları
THINK_SPLITTERS = (
    "</think>",
    "</redacted_reasoning>",
)


def _ocr_prompt() -> str:
    custom = os.environ.get("OCR_PROMPT", "").strip()
    if custom:
        return custom
    path = os.environ.get("OCR_PROMPT_FILE", "").strip()
    if path and Path(path).is_file():
        return Path(path).read_text(encoding="utf-8").strip()
    return DEFAULT_OCR_PROMPT


def safe_file_name(record: dict) -> str:
    file_name = record.get("fileName") or record.get("url", "").split("/")[-1]
    if not file_name:
        file_name = f"document_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
    if not file_name.lower().endswith(".pdf"):
        file_name = f"{file_name}.pdf"
    return file_name.replace("/", "_").replace("\\", "_")


def safe_image_name(record: dict) -> str:
    file_name = record.get("fileName") or record.get("url", "").split("/")[-1]
    if not file_name:
        file_name = f"image_{datetime.now().strftime('%Y%m%d_%H%M%S')}.png"
    low = file_name.lower()
    if not low.endswith((".png", ".jpg", ".jpeg", ".webp")):
        file_name = f"{Path(file_name).stem}.png"
    return file_name.replace("/", "_").replace("\\", "_")


def get_pdf_path(record: dict) -> Path:
    file_name = safe_file_name(record)
    pdf_path = PDF_DIR / file_name
    pdf_base64 = record.get("pdfBase64")
    if pdf_base64:
        pdf_bytes = base64.b64decode(pdf_base64)
        pdf_path.write_bytes(pdf_bytes)
        return pdf_path
    url = record.get("url", "")
    if not url:
        raise ValueError("pdfBase64 veya url bulunamadı.")
    headers = {
        "User-Agent": "Mozilla/5.0",
        "Accept": "application/pdf,*/*",
        "Connection": "close",
    }
    response = requests.get(url, headers=headers, timeout=(20, 180), verify=True)
    response.raise_for_status()
    pdf_path.write_bytes(response.content)
    return pdf_path


def pdf_to_images(pdf_path: Path, max_pages: int = 5, dpi: int = 200) -> list[Path]:
    doc = fitz.open(pdf_path)
    image_paths: list[Path] = []
    for page_index in range(min(len(doc), max_pages)):
        page = doc[page_index]
        pix = page.get_pixmap(dpi=dpi)
        image_path = IMG_DIR / f"{pdf_path.stem}_page_{page_index + 1}.png"
        pix.save(str(image_path))
        image_paths.append(image_path)
    doc.close()
    return image_paths


def image_to_base64(image_path: Path) -> str:
    return base64.b64encode(image_path.read_bytes()).decode("utf-8")


def ocr_image(image_path: Path, prompt: str | None = None) -> str:
    image_b64 = image_to_base64(image_path)
    use_prompt = prompt if prompt is not None else _ocr_prompt()
    payload = {
        "model": MODEL_NAME,
        "messages": [
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": use_prompt},
                    {
                        "type": "image_url",
                        "image_url": {"url": f"data:image/png;base64,{image_b64}"},
                    },
                ],
            }
        ],
        "temperature": 0,
    }
    response = requests.post(VLLM_URL, json=payload, timeout=300)
    response.raise_for_status()
    data = response.json()
    result = data["choices"][0]["message"]["content"].strip()
    for marker in THINK_SPLITTERS:
        if marker in result:
            result = result.split(marker)[-1]
    return result.strip()


def _record_from_image_b64(record: dict) -> tuple[list[Path], str]:
    """Tek görsel (png/jpeg base64) — PDF yok."""
    img_b64 = record.get("imageBase64") or record.get("pngBase64")
    if not img_b64:
        raise ValueError("imageBase64 veya pngBase64 bulunamadı.")
    img_path = IMG_DIR / safe_image_name(record)
    img_path.write_bytes(base64.b64decode(img_b64))
    return [img_path], img_path.stem


def process_pdf(record: dict) -> dict:
    """Sadece OCR: PDF veya tek görsel base64."""
    texts: list[str] = []
    image_paths: list[Path]

    if record.get("imageBase64") or record.get("pngBase64"):
        image_paths, _ = _record_from_image_b64(record)
    else:
        pdf_path = get_pdf_path(record)
        image_paths = pdf_to_images(pdf_path, max_pages=5, dpi=200)

    for image_path in image_paths:
        text = ocr_image(image_path)
        if text:
            texts.append(text)
    full_text = "\n\n".join(texts).strip()
    return {
        **record,
        "content": full_text,
        "text": full_text,
        "contentOk": len(full_text.replace(" ", "")) > 100,
        "pageCountProcessed": len(image_paths),
    }


def process_pdf_with_bordro(record: dict) -> dict:
    """OCR + payroll_bordro_extract alanları."""
    base = process_pdf(record)
    ext = extract_payroll_fields(base.get("text") or base.get("content") or "")
    return {**base, "bordro": ext}


@app.route("/ocr-pdfs", methods=["POST"])
def ocr_pdfs():
    payload = request.get_json(force=True)
    records = payload.get("records", [])
    results = []
    for record in records:
        try:
            results.append(process_pdf(record))
        except Exception as e:
            print("OCR işleminde hata oluştu:")
            print(traceback.format_exc())
            results.append(
                {
                    **record,
                    "content": "",
                    "text": "",
                    "contentOk": False,
                    "error": str(e),
                }
            )
    return jsonify({"success": True, "count": len(results), "results": results})


@app.route("/bordro/ocr-records", methods=["POST"])
def bordro_ocr_records():
    """PDF/url/base64 veya imageBase64 → OCR metni + bordro alanları (JSON)."""
    payload = request.get_json(force=True)
    records = payload.get("records", [])
    results = []
    for record in records:
        try:
            results.append(process_pdf_with_bordro(record))
        except Exception as e:
            print("Bordro OCR hatası:")
            print(traceback.format_exc())
            results.append(
                {
                    **record,
                    "content": "",
                    "text": "",
                    "contentOk": False,
                    "bordro": {},
                    "error": str(e),
                }
            )
    return jsonify({"success": True, "count": len(results), "results": results})


@app.route("/bordro/ocr-excel", methods=["POST"])
def bordro_ocr_excel():
    """Aynı işlem; yanıt tek .xlsx dosyası (tüm kayıtlar satır olarak)."""
    payload = request.get_json(force=True)
    records = payload.get("records", [])
    rows: list[dict] = []
    errors: list[dict] = []
    for i, record in enumerate(records):
        try:
            rows.append(process_pdf_with_bordro(record))
        except Exception as e:
            print(traceback.format_exc())
            errors.append({"index": i, "error": str(e), "record": record})
            rows.append(
                {
                    **record,
                    "content": "",
                    "text": "",
                    "contentOk": False,
                    "error": str(e),
                }
            )
    xlsx = records_to_excel_bytes(rows)
    buf = BytesIO(xlsx)
    buf.seek(0)
    fname = f"bordro_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    resp = send_file(
        buf,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name=fname,
    )
    if errors:
        resp.headers["X-Bordro-Errors"] = str(len(errors))
    return resp


@app.route("/health", methods=["GET"])
def health():
    return jsonify({"success": True, "status": "running", "model": MODEL_NAME})


if __name__ == "__main__":
    host = os.environ.get("HOST", "0.0.0.0")
    port = int(os.environ.get("PORT", "5055"))
    app.run(host=host, port=port)
