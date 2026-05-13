"""
Maaş bordrosu / benzeri belge metninden alan çıkarımı ve Excel'e yazma.

OCR veya LLM ile üretilmiş düz metin üzerinde çalışır. Flask akışında
process_pdf sonrası dönen `content` / `text` bu fonksiyona verilebilir.

Çıkarılan alanlar:
  - net_tutar: "net ödenen", "ele geçen" vb. ibarelerin karşısındaki rakam
  - ad_soyad: bordro sahibi adı-soyadı (heuristik)
  - bordro_tarihi: bordronun verildiği / düzenlendiği tarih
"""

from __future__ import annotations

import argparse
import json
import re
from datetime import datetime
from io import BytesIO
from pathlib import Path
from typing import Any

from openpyxl import Workbook


# --- Sayı normalizasyonu (12.345,67 veya 12345,67 veya 12345.67) ---

def _parse_turkish_number(raw: str) -> float | None:
    s = raw.strip().replace(" ", "")
    if not s:
        return None
    # Son ayırıcı ondalık kabul et
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        parts = s.split(",")
        if len(parts[-1]) == 2 and len(parts) == 2:
            s = parts[0].replace(".", "") + "." + parts[1]
        else:
            s = s.replace(",", ".")
    else:
        s = s.replace(".", "") if s.count(".") > 1 or (s.count(".") == 1 and len(s.split(".")[-1]) == 3) else s
    try:
        return float(s)
    except ValueError:
        return None


_NUM_TOKEN = r"[\d]{1,3}(?:\.\d{3})*(?:,\d{1,4})?|\d+(?:[.,]\d{1,4})?"


def _find_amount_near_keywords(text: str, keywords: tuple[str, ...]) -> tuple[float | None, str | None]:
    """
    Anahtar kelimeden sonra (aynı satır veya kısa mesafede) geçen ilk makul tutarı döndürür.
    """
    lines = text.splitlines()

    for kw in keywords:
        kw_l = kw.lower()
        for i, line in enumerate(lines):
            if kw_l not in line.lower():
                continue
            # Aynı satırda: etiketten sonra gelen sayı
            after = re.split(re.escape(kw), line, maxsplit=1, flags=re.IGNORECASE)
            if len(after) > 1:
                tail = after[1]
                m = re.search(_NUM_TOKEN, tail)
                if m:
                    val = _parse_turkish_number(m.group(0))
                    if val is not None and val > 0:
                        return val, m.group(0).strip()
            # Sonraki 2 satırda sayı ara
            blob = "\n".join(lines[i : i + 3])
            pos = blob.lower().find(kw_l)
            if pos != -1:
                tail = blob[pos + len(kw) : pos + len(kw) + 120]
                m = re.search(_NUM_TOKEN, tail)
                if m:
                    val = _parse_turkish_number(m.group(0))
                    if val is not None and val > 0:
                        return val, m.group(0).strip()
    return None, None


_NET_KEYWORDS = (
    "ele geçen",
    "ele gecen",
    "net ödenen",
    "net odenen",
    "net ücret",
    "net ucret",
    "net ödenecek",
    "net odenecek",
    "ödenecek net",
    "odenecek net",
    "net maas",
    "net maaş",
    "net tutar",
    "net alacak",
    "hesaba geçen",
    "hesaba gecen",
)


_DATE_PATTERNS = (
    re.compile(
        r"\b(\d{1,2})[./\-](\d{1,2})[./\-](\d{2,4})\b"
    ),  # GG.AA.YYYY
    re.compile(
        r"\b(\d{4})[./\-](\d{1,2})[./\-](\d{1,2})\b"
    ),  # YYYY.AA.GG
)


def _normalize_date(d: int, m: int, y: int) -> str | None:
    if y < 100:
        y += 2000 if y < 50 else 1900
    try:
        datetime(y, m, d)
        return f"{d:02d}.{m:02d}.{y}"
    except ValueError:
        return None


def _parse_date_groups(g: tuple[str, str, str]) -> str | None:
    """GG.AA.YYYY (varsayılan) veya YYYY.AA.GG."""
    a, b, c = g[0], g[1], g[2]
    a_i, b_i, c_i = int(a), int(b), int(c)
    if len(c) == 4 and 1900 <= c_i <= 2100:
        if a_i > 12:
            return _normalize_date(a_i, b_i, c_i)
        if b_i > 12:
            return _normalize_date(a_i, b_i, c_i)
        return _normalize_date(a_i, b_i, c_i)
    if len(a) == 4 and 1900 <= a_i <= 2100:
        return _normalize_date(c_i, b_i, a_i)
    y = c_i
    if y < 100:
        y += 2000 if y < 50 else 1900
    if b_i > 12:
        return _normalize_date(b_i, a_i, y)
    return _normalize_date(a_i, b_i, y)


def _extract_dates(text: str) -> list[str]:
    found: list[str] = []
    for rx in _DATE_PATTERNS:
        for m in rx.finditer(text):
            g = m.groups()
            if len(g) != 3:
                continue
            out = _parse_date_groups(g)
            if out:
                found.append(out)
    return found


_DATE_LINE_KEYWORDS = (
    "bordro tarihi",
    "düzenleme tarihi",
    "duzenleme tarihi",
    "ödeme tarihi",
    "odeme tarihi",
    "kesinti tarihi",
    "belge tarihi",
    "tarih",
)


def _extract_bordro_tarihi(text: str) -> str | None:
    lines = text.splitlines()
    for line in lines:
        low = line.lower()
        for kw in _DATE_LINE_KEYWORDS:
            if kw in low:
                for rx in _DATE_PATTERNS:
                    mm = rx.search(line)
                    if mm:
                        out = _parse_date_groups(mm.groups())
                        if out:
                            return out
    dates = _extract_dates(text)
    return dates[-1] if dates else None


_NAME_LINE_PATTERNS = (
    re.compile(
        r"(?:ad[ıi]\s*soyad[ıi]|ad\s*soyad|çalışan(?:ın)?\s*ad[ıi]\s*soyad[ıi]|personel\s*ad[ıi]\s*soyad[ıi]|isim)\s*[:\-]?\s*(.+)",
        re.IGNORECASE,
    ),
    re.compile(
        r"(?:ad[ıi]\s*soyad[ıi])\s+([A-ZÇĞİÖŞÜa-zçğıöşü]+(?:\s+[A-ZÇĞİÖŞÜa-zçğıöşü]+)+)",
        re.IGNORECASE,
    ),
)


def _clean_name(s: str) -> str:
    s = s.strip()
    s = re.sub(r"\s+", " ", s)
    # Satır sonu veya tablo artıkları
    s = re.split(r"\s{2,}|\t", s)[0]
    s = re.split(r"\d", s)[0].strip(" :-")
    return s[:120] if len(s) > 120 else s


def _extract_ad_soyad(text: str) -> str | None:
    for line in text.splitlines():
        line_stripped = line.strip()
        if len(line_stripped) < 5:
            continue
        for rx in _NAME_LINE_PATTERNS:
            m = rx.search(line_stripped)
            if m:
                name = _clean_name(m.group(1))
                if 3 <= len(name) <= 80 and not re.fullmatch(r"[\d.,\s]+", name):
                    return name
    return None


def extract_payroll_fields(text: str) -> dict[str, Any]:
    """
    OCR metninden bordro alanlarını çıkarır.

    Dönüş anahtarları: net_tutar, net_tutar_ham, ad_soyad, bordro_tarihi
    """
    t = text or ""
    net_val, net_raw = _find_amount_near_keywords(t, _NET_KEYWORDS)
    return {
        "net_tutar": net_val,
        "net_tutar_ham": net_raw,
        "ad_soyad": _extract_ad_soyad(t),
        "bordro_tarihi": _extract_bordro_tarihi(t),
    }


def _build_payroll_workbook(rows: list[dict[str, Any]], sheet_name: str = "Bordro") -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name[:31] if sheet_name else "Sheet"

    headers = (
        "Ad Soyad",
        "Net ödenen / Ele geçen (TL)",
        "Net (ham metin)",
        "Bordro tarihi",
        "Kaynak dosya",
        "contentOk",
    )
    ws.append(list(headers))

    for r in rows:
        ext = extract_payroll_fields(r.get("text") or r.get("content") or "")
        net = ext.get("net_tutar")
        ws.append(
            [
                ext.get("ad_soyad") or "",
                net if net is not None else "",
                ext.get("net_tutar_ham") or "",
                ext.get("bordro_tarihi") or "",
                r.get("fileName") or r.get("url") or "",
                r.get("contentOk", ""),
            ]
        )
    return wb


def records_to_excel(
    rows: list[dict[str, Any]],
    excel_path: str | Path,
    sheet_name: str = "Bordro",
) -> Path:
    """
    Her satırda en azından şu sütunlar olur (yoksa boş):
      Net ödenen / Ele geçen (TL), Ad Soyad, Bordro tarihi
    """
    path = Path(excel_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = _build_payroll_workbook(rows, sheet_name)
    wb.save(path)
    return path


def records_to_excel_bytes(rows: list[dict[str, Any]], sheet_name: str = "Bordro") -> bytes:
    """Aynı Excel içeriğini .xlsx baytı olarak döndürür (HTTP yanıtı için)."""
    buf = BytesIO()
    wb = _build_payroll_workbook(rows, sheet_name)
    wb.save(buf)
    return buf.getvalue()


def _cli() -> None:
    p = argparse.ArgumentParser(description="Bordro metninden alan çıkar veya Excel üret.")
    p.add_argument("--text-file", type=Path, help="UTF-8 OCR metin dosyası")
    p.add_argument("--json-records", type=Path, help='Flask benzeri {"records":[{...,"text":"..."}]} JSON')
    p.add_argument("--excel-out", type=Path, default=Path("bordro_cikti.xlsx"))
    p.add_argument("--print-json", action="store_true", help="Sadece çıkarımı stdout'a yaz")
    args = p.parse_args()

    rows: list[dict[str, Any]] = []
    if args.json_records:
        data = json.loads(args.json_records.read_text(encoding="utf-8"))
        rows = data.get("records", data) if isinstance(data, dict) else data
    elif args.text_file:
        text = args.text_file.read_text(encoding="utf-8")
        rows = [{"text": text, "fileName": str(args.text_file)}]
    else:
        p.error("--text-file veya --json-records gerekli")

    if args.print_json:
        for r in rows:
            t = r.get("text") or r.get("content") or ""
            print(json.dumps(extract_payroll_fields(t), ensure_ascii=False, indent=2))
        return

    path = records_to_excel(rows, args.excel_out)
    print(f"Yazıldı: {path.resolve()}")


if __name__ == "__main__":
    _cli()
