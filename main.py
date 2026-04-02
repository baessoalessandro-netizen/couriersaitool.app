import io
import os
import re
import json
import uuid
from collections import defaultdict
from typing import Optional, Any

import fitz  # PyMuPDF
import pandas as pd

from fastapi import FastAPI, UploadFile, File
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import HTMLResponse, JSONResponse, FileResponse

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter


app = FastAPI(title="Controllo Fatture Corrieri")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


# =========================================================
# UTILITA'
# =========================================================

def normalize_text(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).strip().lower()
    replacements = {
        "à": "a", "á": "a",
        "è": "e", "é": "e",
        "ì": "i", "í": "i",
        "ò": "o", "ó": "o",
        "ù": "u", "ú": "u",
    }
    for old, new in replacements.items():
        text = text.replace(old, new)
    text = re.sub(r"[^\w\s\*]", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def normalize_column_name(col_name: str) -> str:
    text = str(col_name).strip().lower()
    replacements = {
        "à": "a", "á": "a",
        "è": "e", "é": "e",
        "ì": "i", "í": "i",
        "ò": "o", "ó": "o",
        "ù": "u", "ú": "u",
        ".": " ", "/": " ", "-": " ", "(": " ", ")": " ",
        ":": " ", ",": " ", "'": " ", "°": " ",
    }
    for old, new in replacements.items():
        text = text.replace(old, new)
    text = re.sub(r"[^\w\s\*]", " ", text)
    text = re.sub(r"\s+", "_", text).strip("_")
    return text


def make_unique_columns(columns: list[str]) -> list[str]:
    counts: dict[str, int] = {}
    out: list[str] = []
    for col in columns:
        if col not in counts:
            counts[col] = 0
            out.append(col)
        else:
            counts[col] += 1
            out.append(f"{col}_{counts[col]}")
    return out


def normalize_dataframe_columns(df: pd.DataFrame) -> tuple[pd.DataFrame, dict[str, str]]:
    original_columns = [str(c) for c in df.columns]
    normalized_columns = [normalize_column_name(c) for c in original_columns]
    normalized_columns = make_unique_columns(normalized_columns)

    out = df.copy()
    out.columns = normalized_columns
    return out, dict(zip(original_columns, normalized_columns))


def safe_to_float(value: Any) -> Optional[float]:
    if value is None:
        return None
    if isinstance(value, (int, float)):
        if pd.isna(value):
            return None
        return float(value)

    text = str(value).strip()
    if not text:
        return None

    # supporta sia formato IT che EN
    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    else:
        text = text.replace(",", ".")

    text = re.sub(r"[^0-9\.\-]", "", text)
    if text in {"", "-", ".", "-."}:
        return None

    try:
        return float(text)
    except Exception:
        return None


def safe_to_int(value: Any) -> Optional[int]:
    num = safe_to_float(value)
    return int(num) if num is not None else None


def parse_yyyymmdd(value: Any) -> Optional[str]:
    if value is None:
        return None
    text = re.sub(r"[^0-9]", "", str(value).strip())
    if len(text) != 8:
        return None
    try:
        dt = pd.to_datetime(text, format="%Y%m%d", errors="raise")
        return dt.strftime("%Y-%m-%d")
    except Exception:
        return None


def parse_number_it(text: Any) -> Optional[float]:
    if text is None:
        return None
    return safe_to_float(text)


def json_safe(value: Any) -> Any:
    if isinstance(value, dict):
        return {k: json_safe(v) for k, v in value.items()}
    if isinstance(value, list):
        return [json_safe(v) for v in value]
    if isinstance(value, tuple):
        return [json_safe(v) for v in value]
    try:
        if pd.isna(value):
            return None
    except Exception:
        pass
    return value


def choose_month_label(date_value: Any) -> str:
    if date_value is None or str(date_value).strip() == "":
        return "Senza_Data"
    try:
        dt = pd.to_datetime(date_value)
        mesi = {
            1: "Gennaio", 2: "Febbraio", 3: "Marzo", 4: "Aprile",
            5: "Maggio", 6: "Giugno", 7: "Luglio", 8: "Agosto",
            9: "Settembre", 10: "Ottobre", 11: "Novembre", 12: "Dicembre",
        }
        return f"{mesi[dt.month]}_{dt.year}"
    except Exception:
        return "Senza_Data"


# =========================================================
# MAPPE GEOGRAFICHE
# =========================================================

PROVINCE_TO_REGION = {
    "AO": "VALLE_D_AOSTA",
    "TO": "PIEMONTE", "VC": "PIEMONTE", "NO": "PIEMONTE", "CN": "PIEMONTE", "AT": "PIEMONTE", "AL": "PIEMONTE", "BI": "PIEMONTE", "VB": "PIEMONTE",
    "IM": "LIGURIA", "SV": "LIGURIA", "GE": "LIGURIA", "SP": "LIGURIA",
    "MI": "LOMBARDIA", "BG": "LOMBARDIA", "BS": "LOMBARDIA", "CO": "LOMBARDIA", "CR": "LOMBARDIA", "LC": "LOMBARDIA", "LO": "LOMBARDIA", "MN": "LOMBARDIA", "MB": "LOMBARDIA", "PV": "LOMBARDIA", "SO": "LOMBARDIA", "VA": "LOMBARDIA",
    "TN": "TRENTINO_ALTO_ADIGE", "BZ": "TRENTINO_ALTO_ADIGE",
    "VR": "VENETO", "VI": "VENETO", "BL": "VENETO", "TV": "VENETO", "VE": "VENETO", "PD": "VENETO", "RO": "VENETO",
    "UD": "FRIULI_VENEZIA_GIULIA", "GO": "FRIULI_VENEZIA_GIULIA", "PN": "FRIULI_VENEZIA_GIULIA", "TS": "FRIULI_VENEZIA_GIULIA",
    "BO": "EMILIA_ROMAGNA", "FE": "EMILIA_ROMAGNA", "FC": "EMILIA_ROMAGNA", "MO": "EMILIA_ROMAGNA", "PR": "EMILIA_ROMAGNA", "PC": "EMILIA_ROMAGNA", "RA": "EMILIA_ROMAGNA", "RE": "EMILIA_ROMAGNA", "RN": "EMILIA_ROMAGNA",
    "FI": "TOSCANA", "AR": "TOSCANA", "GR": "TOSCANA", "LI": "TOSCANA", "LU": "TOSCANA", "MS": "TOSCANA", "PI": "TOSCANA", "PT": "TOSCANA", "PO": "TOSCANA", "SI": "TOSCANA",
    "PG": "UMBRIA", "TR": "UMBRIA",
    "AN": "MARCHE", "AP": "MARCHE", "FM": "MARCHE", "MC": "MARCHE", "PU": "MARCHE",
    "RM": "LAZIO", "FR": "LAZIO", "LT": "LAZIO", "RI": "LAZIO", "VT": "LAZIO",
    "AQ": "ABRUZZO", "CH": "ABRUZZO", "PE": "ABRUZZO", "TE": "ABRUZZO",
    "CB": "MOLISE", "IS": "MOLISE",
    "NA": "CAMPANIA", "AV": "CAMPANIA", "BN": "CAMPANIA", "CE": "CAMPANIA", "SA": "CAMPANIA",
    "BA": "PUGLIA", "BT": "PUGLIA", "BR": "PUGLIA", "FG": "PUGLIA", "LE": "PUGLIA", "TA": "PUGLIA",
    "MT": "BASILICATA", "PZ": "BASILICATA",
    "CS": "CALABRIA", "CZ": "CALABRIA", "KR": "CALABRIA", "RC": "CALABRIA", "VV": "CALABRIA",
    "PA": "SICILIA", "AG": "SICILIA", "CL": "SICILIA", "CT": "SICILIA", "EN": "SICILIA", "ME": "SICILIA", "RG": "SICILIA", "SR": "SICILIA", "TP": "SICILIA",
    "CA": "SARDEGNA", "NU": "SARDEGNA", "OR": "SARDEGNA", "SS": "SARDEGNA", "SU": "SARDEGNA",
}

REGION_PATTERNS = {
    "VALLE_D_AOSTA": [r"VAL D[' ]AOSTA", r"VALLE D[' ]AOSTA"],
    "PIEMONTE": [r"PIEMONTE"],
    "LOMBARDIA": [r"LOMBARDIA"],
    "LIGURIA": [r"LIGURIA"],
    "VENETO": [r"VENETO"],
    "FRIULI_VENEZIA_GIULIA": [r"FRIULI\s*VG", r"FRIULI VENEZIA GIULIA"],
    "TRENTINO_ALTO_ADIGE": [r"TRENTINO A\.?A\.?", r"TRENTINO ALTO ADIGE"],
    "EMILIA_ROMAGNA": [r"EMILIA ROMAGNA"],
    "TOSCANA": [r"TOSCANA"],
    "UMBRIA": [r"UMBRIA"],
    "LAZIO": [r"LAZIO"],
    "MARCHE": [r"MARCHE"],
    "ABRUZZO": [r"ABRUZZO"],
    "MOLISE": [r"MOLISE"],
    "CAMPANIA": [r"CAMPANIA"],
    "PUGLIA": [r"PUGLIA"],
    "BASILICATA": [r"BASILICATA"],
    "CALABRIA": [r"CALABRIA"],
    "SICILIA": [r"SICILIA"],
    "SARDEGNA": [r"SARDEGNA"],
}


def get_zone_from_province(province: Any) -> str:
    if not province:
        return "ITALIA"

    province = str(province).strip().upper()
    if province in {"CS", "CZ", "KR", "RC", "VV"}:
        return "CALABRIA"
    if province in {"AG", "CL", "CT", "EN", "ME", "PA", "RG", "SR", "TP"}:
        return "SICILIA"
    if province in {"CA", "NU", "OR", "SS", "SU"}:
        return "SARDEGNA"
    return "ITALIA"


def get_region_from_province(province: Any) -> Optional[str]:
    if not province:
        return None
    return PROVINCE_TO_REGION.get(str(province).strip().upper())


# =========================================================
# FATTURA
# =========================================================

def extract_text_from_pdf_bytes(pdf_bytes: bytes) -> str:
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    parts = []
    for page in doc:
        parts.append(page.get_text("text"))
    doc.close()
    return "\n".join(parts)


def parse_brt_invoice_pdf_to_dataframe(pdf_bytes: bytes) -> pd.DataFrame:
    text = extract_text_from_pdf_bytes(pdf_bytes)
    if not text or len(text.strip()) < 50:
        raise ValueError("PDF fattura vuoto o non leggibile.")

    lines = [line.strip() for line in text.splitlines() if line.strip()]
    rows = []

    for line in lines:
        clean = re.sub(r"\s+", " ", line)
        shipment_match = re.search(r"\b(\d{4,15})\b", clean)
        euro_values = re.findall(r"\d+[.,]\d{2,3}", clean)
        if shipment_match and euro_values:
            rows.append({
                "numero_sped": shipment_match.group(1),
                "porto": euro_values[-1],
                "imponibile_iva": euro_values[-1],
            })

    if not rows:
        raise ValueError("PDF fattura non leggibile in formato tabellare. Usa CSV/XLSX oppure un PDF testuale strutturato.")

    df = pd.DataFrame(rows)
    base_cols = [
        "data_fattura_amg", "data_ritiro_amg", "numero_fattura", "ragione_sociale_destinat",
        "provincia_destinatario", "localita_destinatario", "numero_colli",
        "peso_bollettato_in_kg", "peso_rilevato_in_kg", "volume_da_fatturare", "volume_rilevato",
        "codice_tariffa", "cod_tassazione_destinatario", "riferim_mittente_numerico",
        "riferim_mittente_alfabetico", "cumulativo_altre_varie"
    ]
    for col in base_cols:
        if col not in df.columns:
            df[col] = ""
    for i in range(1, 9):
        if f"sigla_varia_{i}" not in df.columns:
            df[f"sigla_varia_{i}"] = ""
        if f"varia_{i}" not in df.columns:
            df[f"varia_{i}"] = ""
    return df


def load_invoice_dataframe(contents: bytes, filename: str) -> pd.DataFrame:
    filename = (filename or "").lower().strip()

    if filename.endswith(".xlsx"):
        return pd.read_excel(io.BytesIO(contents), engine="openpyxl")

    if filename.endswith(".xls"):
        return pd.read_excel(io.BytesIO(contents), engine="xlrd")

    if filename.endswith(".csv"):
        attempts = [
            {"sep": ";", "encoding": "utf-8"},
            {"sep": ";", "encoding": "latin1"},
            {"sep": ";", "encoding": "cp1252"},
            {"sep": ",", "encoding": "utf-8"},
            {"sep": ",", "encoding": "latin1"},
            {"sep": ",", "encoding": "cp1252"},
        ]
        last_error: Optional[Exception] = None
        for attempt in attempts:
            try:
                return pd.read_csv(io.BytesIO(contents), sep=attempt["sep"], encoding=attempt["encoding"])
            except Exception as exc:
                last_error = exc
        raise ValueError(f"Impossibile leggere il CSV: {last_error}")

    if filename.endswith(".pdf"):
        return parse_brt_invoice_pdf_to_dataframe(contents)

    raise ValueError("Formato fattura non supportato. Carica .csv, .xlsx, .xls o .pdf")


def classify_invoice_file(df: pd.DataFrame) -> str:
    cols = set(df.columns)
    markers = {
        "porto", "imponibile_iva", "numero_fattura", "data_fattura_amg",
        "sigla_varia_1", "varia_1", "numero_sped",
    }
    return "invoice_like" if len(cols.intersection(markers)) >= 4 else "unknown"


def detect_invoice_fields(df: pd.DataFrame) -> dict[str, Optional[str]]:
    cols = set(df.columns)
    return {
        "shipment_number": "numero_sped" if "numero_sped" in cols else None,
        "invoice_date": "data_fattura_amg" if "data_fattura_amg" in cols else None,
        "pickup_date": "data_ritiro_amg" if "data_ritiro_amg" in cols else None,
        "invoice_number": "numero_fattura" if "numero_fattura" in cols else None,
        "recipient": "ragione_sociale_destinat" if "ragione_sociale_destinat" in cols else None,
        "province": "provincia_destinatario" if "provincia_destinatario" in cols else None,
        "locality": "localita_destinatario" if "localita_destinatario" in cols else None,
        "packages": "numero_colli" if "numero_colli" in cols else None,
        "actual_weight_billed": "peso_bollettato_in_kg" if "peso_bollettato_in_kg" in cols else None,
        "actual_weight_measured": "peso_rilevato_in_kg" if "peso_rilevato_in_kg" in cols else None,
        "volume_billed": "volume_da_fatturare" if "volume_da_fatturare" in cols else None,
        "volume_measured": "volume_rilevato" if "volume_rilevato" in cols else None,
        "freight_amount": "porto" if "porto" in cols else None,
        "total_amount": "imponibile_iva" if "imponibile_iva" in cols else None,
        "tariff_code": "codice_tariffa" if "codice_tariffa" in cols else None,
        "taxation_code": "cod_tassazione_destinatario" if "cod_tassazione_destinatario" in cols else None,
        "sender_ref_num": "riferim_mittente_numerico" if "riferim_mittente_numerico" in cols else None,
        "sender_ref_alpha": "riferim_mittente_alfabetico" if "riferim_mittente_alfabetico" in cols else None,
    }


ACCESSORY_CODE_MAP = {
    "a": "pod", "A": "appointment", "*": "rerouting", "c": "notice_left", "C": "notice_left",
    "g": "cash_on_delivery_fee", "G": "cash_on_delivery_fee", "i": "incomplete_parcels", "I": "storage",
    "j": "handling", "J": "island", "k": "remote_area", "K": "remote_area", "o": "document_request",
    "O": "document_request", "q": "ztl", "Q": "ztl", "s": "safety", "S": "gdo", "w": "cash_on_delivery_collection",
    "W": "cash_on_delivery_collection", "f": "fuel_surcharge", "F": "fuel_surcharge", "z": "management_fee",
    "Z": "management_fee", "u": "tail_lift", "U": "tail_lift", "l": "istat", "L": "istat", "P": "floor_delivery",
    "p": "floor_delivery",
}

NAME_TO_SHORT_CODE = {
    "istat": "L",
    "fuel_surcharge": "f",
    "safety": "s",
    "appointment": "A",
    "handling": "j",
    "incomplete_parcels": "i",
    "document_request": "O",
    "floor_delivery": "P",
    "notice_left": "c",
    "ztl": "Q",
    "remote_area": "K",
    "island": "J",
    "gdo": "S",
    "storage": "I",
    "rerouting": "*",
    "pod": "a",
    "management_fee": "Z",
}


def extract_invoice_accessories(row: pd.Series) -> tuple[dict[str, float], float, float]:
    accessories: dict[str, float] = {}
    total_accessories = 0.0

    for i in range(1, 9):
        sigla = row.get(f"sigla_varia_{i}")
        valore = row.get(f"varia_{i}")
        sigla_norm = str(sigla).strip() if sigla is not None else ""
        amount = safe_to_float(valore)

        if not sigla_norm or amount is None or amount == 0:
            continue

        name = ACCESSORY_CODE_MAP.get(sigla_norm, f"unknown_{sigla_norm}")
        accessories[name] = accessories.get(name, 0.0) + amount
        total_accessories += amount

    cumulative_other = safe_to_float(row.get("cumulativo_altre_varie")) or 0.0
    return accessories, total_accessories, cumulative_other


def choose_best_weight_invoice(row: pd.Series, fields: dict[str, Optional[str]]) -> Optional[float]:
    measured_col = fields.get("actual_weight_measured")
    billed_col = fields.get("actual_weight_billed")

    measured = safe_to_float(row.get(measured_col)) if measured_col else None
    billed = safe_to_float(row.get(billed_col)) if billed_col else None

    if measured is not None and measured > 0:
        return measured
    return billed


def choose_best_volume_invoice(row: pd.Series, fields: dict[str, Optional[str]]) -> Optional[float]:
    measured_col = fields.get("volume_measured")
    billed_col = fields.get("volume_billed")

    measured = safe_to_float(row.get(measured_col)) if measured_col else None
    billed = safe_to_float(row.get(billed_col)) if billed_col else None

    if measured is not None and measured > 0:
        return measured
    return billed


def summarize_invoice_file(df: pd.DataFrame) -> dict[str, Any]:
    total_freight = round(df["porto"].apply(safe_to_float).fillna(0).sum(), 3) if "porto" in df.columns else 0.0
    total_taxable = round(df["imponibile_iva"].apply(safe_to_float).fillna(0).sum(), 3) if "imponibile_iva" in df.columns else 0.0

    accessory_breakdown: dict[str, float] = {}
    total_accessories = 0.0

    for _, row in df.iterrows():
        accessories, row_total, cumulative_other = extract_invoice_accessories(row)
        total_accessories += row_total + cumulative_other
        for k, v in accessories.items():
            accessory_breakdown[k] = accessory_breakdown.get(k, 0.0) + v
        if cumulative_other:
            accessory_breakdown["cumulative_other"] = accessory_breakdown.get("cumulative_other", 0.0) + cumulative_other

    accessory_breakdown = {k: round(v, 3) for k, v in sorted(accessory_breakdown.items())}
    return {
        "rows": int(len(df)),
        "total_freight": round(total_freight, 3),
        "total_accessories": round(total_accessories, 3),
        "total_taxable": round(total_taxable, 3),
        "accessory_breakdown": accessory_breakdown,
    }


def build_invoice_preview(df: pd.DataFrame, fields: dict[str, Optional[str]], max_rows: int = 15) -> list[dict[str, Any]]:
    preview = []
    for _, row in df.head(max_rows).iterrows():
        actual_weight = choose_best_weight_invoice(row, fields)
        volume = choose_best_volume_invoice(row, fields)
        volumetric_weight = volume * 200 if volume is not None else None
        chargeable_weight = max(actual_weight or 0, volumetric_weight or 0) if (actual_weight is not None or volumetric_weight is not None) else None

        billed_freight = safe_to_float(row.get(fields["freight_amount"])) if fields.get("freight_amount") else None
        billed_total = safe_to_float(row.get(fields["total_amount"])) if fields.get("total_amount") else None
        accessories, accessories_total, cumulative_other = extract_invoice_accessories(row)

        preview.append({
            "shipment_number": row.get(fields["shipment_number"]) if fields.get("shipment_number") else None,
            "recipient": row.get(fields["recipient"]) if fields.get("recipient") else None,
            "province": row.get(fields["province"]) if fields.get("province") else None,
            "actual_weight": actual_weight,
            "volume_m3": volume,
            "volumetric_weight": volumetric_weight,
            "chargeable_weight": chargeable_weight,
            "freight_amount": billed_freight,
            "accessories_total": accessories_total,
            "cumulative_other": cumulative_other,
            "row_total_in_file": billed_total,
            "accessories": accessories,
        })
    return preview


# =========================================================
# PDF CONTRATTO
# =========================================================

def extract_pdf_text_by_page(pdf_bytes: bytes) -> list[dict[str, Any]]:
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    pages: list[dict[str, Any]] = []
    for i, page in enumerate(doc):
        pages.append({"page_number": i + 1, "text": page.get_text("text")})
    doc.close()
    return pages


def summarize_pdf(pages: list[dict[str, Any]]) -> dict[str, Any]:
    return {
        "total_pages": len(pages),
        "total_characters": sum(len(p["text"]) for p in pages),
        "pages_preview": [{"page_number": p["page_number"], "text_preview": p["text"][:2000]} for p in pages[:3]],
    }


def find_relevant_pdf_lines(pages: list[dict[str, Any]]) -> list[dict[str, Any]]:
    keywords = [
        "tariff", "kg", "quint", "peso", "volume", "volum",
        "istat", "fuel", "safety", "ztl", "disagi", "isola",
        "handling", "pod", "appunt", "sponda", "localita",
        "porto", "nolo", "addebito", "fascia", "scaglione",
        "regione", "a q le", "a spedizione", "priority", "10 30"
    ]
    out = []
    for page in pages:
        for line in page["text"].splitlines():
            clean = normalize_text(line)
            if clean and any(k in clean for k in keywords):
                out.append({"page_number": page["page_number"], "line": line.strip()})
    return out


# =========================================================
# PARSER CONTRATTI
# =========================================================

def detect_contract_model(pdf_pages: list[dict[str, Any]]) -> dict[str, Any]:
    full_text = "\n".join(p["text"] for p in pdf_pages)
    text_norm = normalize_text(full_text)

    has_standard_weight_table = (
        ("0 1" in text_norm and "2 3" in text_norm and "21 30" in text_norm) or
        ("31 50" in text_norm and "71 100" in text_norm and "oltre" in text_norm)
    ) and all(k in text_norm for k in ["italia", "calabria", "sicilia", "sardegna"])

    regional_hits = 0
    for patterns in REGION_PATTERNS.values():
        for pat in patterns:
            if re.search(pat, full_text, flags=re.IGNORECASE):
                regional_hits += 1
                break

    has_a_qle = ("A Q.LE" in full_text.upper()) or ("a q le" in text_norm)
    has_codice_010 = "codice 010" in text_norm

    if has_standard_weight_table:
        return {
            "contract_model_detected": "weight_band_standard",
            "recognition_confidence": 0.96,
            "analysis_mode": "automatic",
            "requires_user_configuration": False,
            "requires_operator_review": False,
            "questions_for_user": []
        }

    if regional_hits >= 10 and has_a_qle and has_codice_010:
        return {
            "contract_model_detected": "regional_qle",
            "recognition_confidence": 0.97,
            "analysis_mode": "automatic",
            "requires_user_configuration": False,
            "requires_operator_review": False,
            "questions_for_user": []
        }

    return {
        "contract_model_detected": "unknown",
        "recognition_confidence": 0.20,
        "analysis_mode": "operator_review",
        "requires_user_configuration": False,
        "requires_operator_review": True,
        "questions_for_user": []
    }


def extract_weight_band_tariff_table(pdf_pages: list[dict[str, Any]]) -> dict[str, dict[str, Optional[float]]]:
    full_text = "\n".join(page["text"] for page in pdf_pages)

    result: dict[str, dict[str, Optional[float]]] = {
        "ITALIA": {}, "CALABRIA": {}, "SICILIA": {}, "SARDEGNA": {},
    }

    first_part_patterns = {
        "ITALIA": r"\*+\s*ITALIA\s*\*+.*?(\d+,\d+)\s+(\d+,\d+)\s+(\d+,\d+)\s+(\d+,\d+)\s+(\d+,\d+)\s+(\d+,\d+)",
        "CALABRIA": r"CALABRIA.*?(\d+,\d+)\s+(\d+,\d+)\s+(\d+,\d+)\s+(\d+,\d+)\s+(\d+,\d+)\s+(\d+,\d+)",
        "SICILIA": r"SICILIA.*?(\d+,\d+)\s+(\d+,\d+)\s+(\d+,\d+)\s+(\d+,\d+)\s+(\d+,\d+)\s+(\d+,\d+)",
        "SARDEGNA": r"SARDEGNA.*?(\d+,\d+)\s+(\d+,\d+)\s+(\d+,\d+)\s+(\d+,\d+)\s+(\d+,\d+)\s+(\d+,\d+)",
    }

    for zone, pattern in first_part_patterns.items():
        match = re.search(pattern, full_text, flags=re.IGNORECASE | re.DOTALL)
        if match:
            vals = [parse_number_it(x) for x in match.groups()]
            result[zone].update({
                "0_1": vals[0], "2_3": vals[1], "4_5": vals[2], "6_10": vals[3], "11_20": vals[4], "21_30": vals[5],
            })

    second_header = r"KG\.\s*31/\s*50\s*51/\s*70\s*71/\s*100\s*OLTRE.*?A SPED\.\s*A SPED\.\s*A SPED\.\s*A Q\.LE"
    second_match = re.search(
        second_header + r"(.*?)(?:Volume merci per la tassazione|Arrotondamenti:)",
        full_text,
        flags=re.IGNORECASE | re.DOTALL
    )

    if second_match:
        second_block = second_match.group(1)
        second_part_patterns = {
            "ITALIA": r"\*+\s*ITALIA\s*\*+.*?(\d+,\d+)\s+(\d+,\d+)\s+(\d+,\d+)\s+(\d+,\d+)",
            "CALABRIA": r"CALABRIA.*?(\d+,\d+)\s+(\d+,\d+)\s+(\d+,\d+)\s+(\d+,\d+)",
            "SICILIA": r"SICILIA.*?(\d+,\d+)\s+(\d+,\d+)\s+(\d+,\d+)\s+(\d+,\d+)",
            "SARDEGNA": r"SARDEGNA.*?(\d+,\d+)\s+(\d+,\d+)\s+(\d+,\d+)\s+(\d+,\d+)",
        }

        for zone, pattern in second_part_patterns.items():
            match = re.search(pattern, second_block, flags=re.IGNORECASE | re.DOTALL)
            if match:
                vals = [parse_number_it(x) for x in match.groups()]
                result[zone].update({
                    "31_50": vals[0], "51_70": vals[1], "71_100": vals[2], "oltre_qle": vals[3],
                })

    return result


def extract_weight_band_rules(pdf_pages: list[dict[str, Any]]) -> dict[str, Any]:
    full_text = "\n".join(page["text"] for page in pdf_pages)
    rules: dict[str, Any] = {"volumetric_ratio": 200}

    patterns = {
        "rerouting_per_qle": r"DIROTTAMENTI.*?(\d+,\d+)",
        "remote_area_per_qle": r"LOCALITA[' ]+DISAGIATE.*?(\d+,\d+)",
        "handling_per_qle": r"HANDLING.*?(\d+,\d+)",
        "gdo_per_qle": r"CONSEGNA A SUPERMERCATI E GDO.*?(\d+,\d+)",
        "priority_pct": r"SERVIZIO PRIORITY.*?(\d+,\d+)\s*%",
        "priority_min": r"SERVIZIO PRIORITY.*?minimo.*?(\d+,\d+)",
        "service_1030_pct": r"SERVIZIO 10:30.*?(\d+,\d+)\s*%",
        "service_1030_min": r"SERVIZIO 10:30.*?minimo.*?(\d+,\d+)",
        "cod_pct": r"PROVVIGIONE CONTRASSEGNO.*?(\d+,\d+)\s*%",
        "cod_min": r"PROVVIGIONE CONTRASSEGNO.*?minimo.*?(\d+,\d+)",
        "appointment_per_shipment": r"CONSEGNE PER APPUNTAMENTO.*?A SPEDIZIONE\s+(\d+,\d+)",
        "pod_per_shipment": r"P\.O\.D\. IMAGE.*?A SPEDIZIONE\s+(\d+,\d+)",
        "document_request_per_shipment": r"RICERCHE ARCHIVIO/DOCUMENTI.*?A SPEDIZIONE\s+(\d+,\d+)",
        "notice_left_per_shipment": r"LASCIATO AVVISO.*?A SPEDIZIONE\s+(\d+,\d+)",
        "ztl_pct": r"ZTL.*?SUL TRASPORTO\s+(\d+,\d+)\s*%",
        "management_fee_per_shipment": r"O\.R\.M\. COMMISSIONATO.*?A SPEDIZIONE\s+(\d+,\d+)",
        "volumetric_ratio": r"kg\.per mc\s+(\d+)",
    }

    for key, pattern in patterns.items():
        match = re.search(pattern, full_text, flags=re.IGNORECASE | re.DOTALL)
        if match:
            rules[key] = int(match.group(1)) if key == "volumetric_ratio" else parse_number_it(match.group(1))
    return rules


def extract_regional_qle_table(pdf_pages: list[dict[str, Any]]) -> dict[str, Optional[float]]:
    full_text = "\n".join(page["text"] for page in pdf_pages)
    table: dict[str, Optional[float]] = {}

    for region_key, patterns in REGION_PATTERNS.items():
        found = None
        for pat in patterns:
            match = re.search(pat + r".*?(\d+,\d+)", full_text, flags=re.IGNORECASE | re.DOTALL)
            if match:
                found = parse_number_it(match.group(1))
                break
        if found is not None:
            table[region_key] = found

    return table


def extract_regional_qle_rules(pdf_pages: list[dict[str, Any]]) -> dict[str, Any]:
    full_text = "\n".join(page["text"] for page in pdf_pages)
    rules: dict[str, Any] = {
        "volumetric_ratio": 200,
        "rounding_rule": "fino_100_di_1_in_1_oltre_50_in_50",
        "tariff_mode": "regional_qle",
    }

    patterns = {
        "rerouting_per_qle": r"DIROTTAMENTI.*?(\d+,\d+)",
        "remote_area_per_qle": r"LOCALITA[' ]+DISAGIATE.*?(\d+,\d+)",
        "handling_per_qle": r"HANDLING.*?(\d+,\d+)",
        "gdo_per_qle": r"CONSEGNA A SUPERMERCATI E GDO.*?(\d+,\d+)",
        "safety_per_kg": r"SAFETY.*?(\d+,\d+)\s+minimo.*?(\d+,\d+)",
        "appointment_per_shipment": r"CONSEGNE PER APPUNTAMENTO.*?A SPEDIZIONE\s+(\d+,\d+)",
        "pod_per_shipment": r"P\.O\.D\. IMAGE.*?A SPEDIZIONE\s+(\d+,\d+)",
        "document_request_per_shipment": r"RICERCHE ARCHIVIO/DOCUMENTI.*?A SPEDIZIONE\s+(\d+,\d+)",
        "notice_left_per_shipment": r"LASCIATO AVVISO.*?A SPEDIZIONE\s+(\d+,\d+)",
        "ztl_pct": r"ZTL.*?SUL TRASPORTO\s+(\d+,\d+)\s*%",
        "management_fee_per_shipment": r"O\.R\.M\. COMMISSIONATO.*?A SPEDIZIONE\s+(\d+,\d+)",
        "ferry_per_kg": r"TRAGHETTI.*?(\d+,\d+)\s+minimo.*?(\d+,\d+)",
        "volumetric_ratio": r"kg\.per mc\s+(\d+)",
    }

    for key, pattern in patterns.items():
        match = re.search(pattern, full_text, flags=re.IGNORECASE | re.DOTALL)
        if not match:
            continue

        if key == "volumetric_ratio":
            rules[key] = int(match.group(1))
        elif key == "safety_per_kg":
            rules["safety_per_kg"] = parse_number_it(match.group(1))
            rules["safety_min"] = parse_number_it(match.group(2))
        elif key == "ferry_per_kg":
            rules["ferry_per_kg"] = parse_number_it(match.group(1))
            rules["ferry_min"] = parse_number_it(match.group(2))
        else:
            rules[key] = parse_number_it(match.group(1))

    return rules


def parse_contract(pdf_pages: list[dict[str, Any]]) -> dict[str, Any]:
    model_info = detect_contract_model(pdf_pages)
    model = model_info["contract_model_detected"]

    parsed_tariff_table = None
    parsed_rules: dict[str, Any] = {}
    volumetric_ratio = 200

    if model == "weight_band_standard":
        parsed_tariff_table = extract_weight_band_tariff_table(pdf_pages)
        parsed_rules = extract_weight_band_rules(pdf_pages)
        volumetric_ratio = parsed_rules.get("volumetric_ratio", 200)

    elif model == "regional_qle":
        parsed_tariff_table = extract_regional_qle_table(pdf_pages)
        parsed_rules = extract_regional_qle_rules(pdf_pages)
        volumetric_ratio = parsed_rules.get("volumetric_ratio", 200)

    return {
        "model_info": model_info,
        "parsed_tariff_table": parsed_tariff_table,
        "parsed_rules": parsed_rules,
        "volumetric_ratio": volumetric_ratio,
    }


# =========================================================
# CALCOLI TARIFFARI
# =========================================================

def infer_shipments_volume_from_rows(rows_count: int) -> str:
    if rows_count < 500:
        return "small"
    if rows_count < 2000:
        return "medium"
    return "large"


def classify_client_auto(rows_count: int, has_second_contract: bool) -> str:
    score = 1 if has_second_contract else 0
    volume_class = infer_shipments_volume_from_rows(rows_count)
    if volume_class == "medium":
        score += 1
    elif volume_class == "large":
        score += 2
    if rows_count >= 5000:
        score += 1

    if score <= 1:
        return "small"
    if score <= 3:
        return "medium"
    return "enterprise"


def get_pricing(tier: str) -> str:
    if tier == "small":
        return "A partire da €29/mese"
    if tier == "medium":
        return "A partire da €79/mese"
    return "Soluzione enterprise su misura"


def determine_brt_tariff_type(chargeable_weight: Optional[float]) -> Optional[str]:
    if chargeable_weight is None:
        return None
    return "a_quintale" if chargeable_weight > 50 else "a_kg"


def round_brt_weight(chargeable_weight: Optional[float], tariff_type: Optional[str]) -> Optional[float]:
    if chargeable_weight is None or tariff_type is None:
        return None

    if tariff_type == "a_kg":
        if chargeable_weight <= 100:
            return float(chargeable_weight)
        excess = chargeable_weight - 100
        rounded_excess = ((int(excess + 49.9999)) // 50) * 50
        return float(100 + rounded_excess)

    if tariff_type == "a_quintale":
        if chargeable_weight <= 100:
            return 100.0
        excess = chargeable_weight - 100
        rounded_excess = ((int(excess + 49.9999)) // 50) * 50
        return float(100 + rounded_excess)

    return None


def get_weight_band(chargeable_weight: Optional[float]) -> Optional[str]:
    if chargeable_weight is None:
        return None
    if chargeable_weight <= 1:
        return "0_1"
    if chargeable_weight <= 3:
        return "2_3"
    if chargeable_weight <= 5:
        return "4_5"
    if chargeable_weight <= 10:
        return "6_10"
    if chargeable_weight <= 20:
        return "11_20"
    if chargeable_weight <= 30:
        return "21_30"
    if chargeable_weight <= 50:
        return "31_50"
    if chargeable_weight <= 70:
        return "51_70"
    if chargeable_weight <= 100:
        return "71_100"
    return "oltre_qle"


def calculate_expected_freight_weight_band(zone: str, chargeable_weight: Optional[float], rounded_weight_for_pricing: Optional[float], tariff_table: dict[str, dict[str, Optional[float]]]) -> tuple[Optional[float], Optional[str]]:
    if zone not in tariff_table or tariff_table[zone] is None:
        return None, None

    band = get_weight_band(chargeable_weight)
    zone_table = tariff_table[zone]

    if band != "oltre_qle":
        return zone_table.get(band), band

    qle_rate = zone_table.get("oltre_qle")
    if qle_rate is None or rounded_weight_for_pricing is None:
        return None, band

    expected = (rounded_weight_for_pricing / 100.0) * qle_rate
    return round(expected, 3), band


def calculate_expected_freight_regional_qle(region_key: Optional[str], rounded_weight_for_pricing: Optional[float], tariff_table: dict[str, Optional[float]]) -> tuple[Optional[float], Optional[str]]:
    if not region_key or not tariff_table:
        return None, None

    region_rate = tariff_table.get(region_key)
    if region_rate is None or rounded_weight_for_pricing is None:
        return None, None

    expected = (rounded_weight_for_pricing / 100.0) * region_rate
    return round(expected, 3), "regional_qle"


def calculate_expected_freight_for_selected_weight(contract_model: str, tariff_table: Any, province: Any, selected_weight: Optional[float], rounded_weight: Optional[float]) -> tuple[Optional[float], str, Optional[str], Optional[str]]:
    zone = get_zone_from_province(province)
    region_key = get_region_from_province(province)

    if contract_model == "weight_band_standard":
        expected_freight, weight_band = calculate_expected_freight_weight_band(zone, selected_weight, rounded_weight, tariff_table)
        return expected_freight, zone, region_key, weight_band

    if contract_model == "regional_qle":
        expected_freight, weight_band = calculate_expected_freight_regional_qle(region_key, rounded_weight, tariff_table)
        return expected_freight, zone, region_key, weight_band

    return None, zone, region_key, None


def estimate_expected_accessory_amount(short_code: str, billed_amount: float, expected_freight: Optional[float], billed_freight: Optional[float], rounded_weight: Optional[float], rules: dict[str, Any]) -> float:
    if billed_amount is None or billed_amount == 0:
        return 0.0

    code = str(short_code)

    # stime con regola contrattuale se disponibile
    if code == "A" and rules.get("appointment_per_shipment") is not None:
        return round(float(rules["appointment_per_shipment"]), 3)
    if code == "a" and rules.get("pod_per_shipment") is not None:
        return round(float(rules["pod_per_shipment"]), 3)
    if code == "O" and rules.get("document_request_per_shipment") is not None:
        return round(float(rules["document_request_per_shipment"]), 3)
    if code == "c" and rules.get("notice_left_per_shipment") is not None:
        return round(float(rules["notice_left_per_shipment"]), 3)
    if code == "Z" and rules.get("management_fee_per_shipment") is not None:
        return round(float(rules["management_fee_per_shipment"]), 3)
    if code == "Q" and rules.get("ztl_pct") is not None and expected_freight is not None:
        return round(expected_freight * (float(rules["ztl_pct"]) / 100.0), 3)
    if code == "s" and rules.get("safety_per_kg") is not None and rounded_weight is not None:
        val = rounded_weight * float(rules["safety_per_kg"])
        if rules.get("safety_min") is not None:
            val = max(val, float(rules["safety_min"]))
        return round(val, 3)

    if code in {"j", "S", "K", "*"} and rounded_weight is not None:
        key_map = {
            "j": "handling_per_qle",
            "S": "gdo_per_qle",
            "K": "remote_area_per_qle",
            "*": "rerouting_per_qle",
        }
        rule_key = key_map[code]
        if rules.get(rule_key) is not None:
            return round((rounded_weight / 100.0) * float(rules[rule_key]), 3)

    # fallback: mantieni lo stesso rapporto percentuale rispetto al nolo fatturato
    if expected_freight is not None and billed_freight not in (None, 0):
        return round((billed_amount / billed_freight) * expected_freight, 3)

    return round(billed_amount, 3)


def build_expected_freight_dataframe_by_contract(df: pd.DataFrame, fields: dict[str, Optional[str]], contract_parsed: dict[str, Any], pricing_mode: str = "strict_contract") -> pd.DataFrame:
    model = contract_parsed["model_info"]["contract_model_detected"]
    tariff_table = contract_parsed["parsed_tariff_table"]
    rules = contract_parsed.get("parsed_rules", {}) or {}
    volumetric_ratio = contract_parsed.get("volumetric_ratio", 200)

    rows: list[dict[str, Any]] = []

    for _, row in df.iterrows():
        actual_weight = choose_best_weight_invoice(row, fields)
        volume = choose_best_volume_invoice(row, fields)
        volumetric_weight = volume * volumetric_ratio if volume is not None else None

        province = row.get(fields["province"]) if fields.get("province") else None
        locality = row.get(fields["locality"]) if fields.get("locality") else None
        invoice_date = parse_yyyymmdd(row.get(fields["invoice_date"])) if fields.get("invoice_date") else None
        pickup_date = parse_yyyymmdd(row.get(fields["pickup_date"])) if fields.get("pickup_date") else None

        billed_freight = safe_to_float(row.get(fields["freight_amount"])) if fields.get("freight_amount") else None
        billed_total = safe_to_float(row.get(fields["total_amount"])) if fields.get("total_amount") else None

        accessories, _, cumulative_other = extract_invoice_accessories(row)

        selected_weight = None
        rounded_weight = None
        expected_freight = None
        selection_reason = None
        weight_band = None
        tariff_type = None
        zone = get_zone_from_province(province)
        region_key = get_region_from_province(province)

        if pricing_mode == "strict_contract":
            selected_weight = max(actual_weight or 0, volumetric_weight or 0) if (actual_weight is not None or volumetric_weight is not None) else None
            tariff_type = determine_brt_tariff_type(selected_weight)
            rounded_weight = round_brt_weight(selected_weight, tariff_type)
            expected_freight, zone, region_key, weight_band = calculate_expected_freight_for_selected_weight(
                contract_model=model,
                tariff_table=tariff_table,
                province=province,
                selected_weight=selected_weight,
                rounded_weight=rounded_weight,
            )
            selection_reason = "max(actual, volumetric)"
        elif pricing_mode == "client_best_case":
            candidates: list[dict[str, Any]] = []
            for label, weight_value in [("actual_weight", actual_weight), ("volumetric_weight", volumetric_weight)]:
                if weight_value is None:
                    continue
                tt = determine_brt_tariff_type(weight_value)
                rw = round_brt_weight(weight_value, tt)
                exp, z, rk, wb = calculate_expected_freight_for_selected_weight(
                    contract_model=model,
                    tariff_table=tariff_table,
                    province=province,
                    selected_weight=weight_value,
                    rounded_weight=rw,
                )
                if exp is not None:
                    candidates.append({
                        "selected_weight": weight_value,
                        "rounded_weight": rw,
                        "expected_freight": exp,
                        "selection_reason": label,
                        "weight_band": wb,
                        "zone": z,
                        "region_key": rk,
                        "tariff_type": tt,
                    })

            if candidates:
                best = min(candidates, key=lambda x: x["expected_freight"])
                selected_weight = best["selected_weight"]
                rounded_weight = best["rounded_weight"]
                expected_freight = best["expected_freight"]
                selection_reason = best["selection_reason"]
                weight_band = best["weight_band"]
                zone = best["zone"]
                region_key = best["region_key"]
                tariff_type = best["tariff_type"]
        else:
            raise ValueError(f"pricing_mode non supportata: {pricing_mode}")

        expected_accessories_by_code: dict[str, float] = {}
        billed_accessories_by_code: dict[str, float] = {}
        for acc_name, billed_amount in accessories.items():
            short_code = NAME_TO_SHORT_CODE.get(acc_name)
            if not short_code:
                continue
            billed_accessories_by_code[short_code] = round(billed_amount, 3)
            expected_accessories_by_code[short_code] = estimate_expected_accessory_amount(
                short_code=short_code,
                billed_amount=billed_amount,
                expected_freight=expected_freight,
                billed_freight=billed_freight,
                rounded_weight=rounded_weight,
                rules=rules,
            )

        billed_accessories_total = round(sum(billed_accessories_by_code.values()) + cumulative_other, 3)
        expected_accessories_total = round(sum(expected_accessories_by_code.values()) + cumulative_other, 3)

        expected_total = round((expected_freight or 0.0) + expected_accessories_total, 3) if expected_freight is not None else None
        freight_delta = round((billed_freight or 0.0) - expected_freight, 3) if billed_freight is not None and expected_freight is not None else None
        total_delta = round((billed_total or 0.0) - expected_total, 3) if billed_total is not None and expected_total is not None else None

        rows.append({
            "invoice_number": row.get(fields["invoice_number"]) if fields.get("invoice_number") else None,
            "invoice_date": invoice_date,
            "pickup_date": pickup_date,
            "month_label": choose_month_label(invoice_date or pickup_date),
            "shipment_number": row.get(fields["shipment_number"]) if fields.get("shipment_number") else None,
            "sender_ref": row.get(fields["sender_ref_alpha"]) if fields.get("sender_ref_alpha") else None,
            "recipient": row.get(fields["recipient"]) if fields.get("recipient") else None,
            "province": province,
            "locality": locality,
            "packages": safe_to_int(row.get(fields["packages"])) if fields.get("packages") else None,
            "actual_weight": actual_weight,
            "volume_m3": volume,
            "volumetric_weight": volumetric_weight,
            "chargeable_weight": selected_weight,
            "tariff_type": tariff_type,
            "rounded_weight_for_pricing": rounded_weight,
            "zone": zone,
            "region_key": region_key,
            "weight_band": weight_band,
            "billed_freight": billed_freight,
            "expected_freight": expected_freight,
            "freight_delta": freight_delta,
            "billed_accessories_total": billed_accessories_total,
            "expected_accessories_total": expected_accessories_total,
            "cumulative_other": round(cumulative_other, 3),
            "billed_total": billed_total,
            "expected_total": expected_total,
            "total_delta": total_delta,
            "tariff_code": row.get(fields["tariff_code"]) if fields.get("tariff_code") else None,
            "taxation_code": row.get(fields["taxation_code"]) if fields.get("taxation_code") else None,
            "accessories": accessories,
            "billed_accessories_by_code": billed_accessories_by_code,
            "expected_accessories_by_code": expected_accessories_by_code,
            "contract_model_used": model,
            "weight_selection_reason": selection_reason,
            "pricing_mode": pricing_mode,
        })

    return pd.DataFrame(rows)


def summarize_expected_freight_analysis(result_df: pd.DataFrame) -> dict[str, Any]:
    return {
        "rows_total": int(len(result_df)),
        "rows_with_expected_tariff": int(result_df["expected_freight"].notna().sum()),
        "rows_without_expected_tariff": int(result_df["expected_freight"].isna().sum()),
        "billed_freight_total": round(result_df["billed_freight"].fillna(0).sum(), 3),
        "expected_freight_total": round(result_df["expected_freight"].fillna(0).sum(), 3),
        "freight_delta_total": round(result_df["freight_delta"].fillna(0).sum(), 3),
        "billed_total_sum": round(result_df["billed_total"].fillna(0).sum(), 3),
        "expected_total_sum": round(result_df["expected_total"].fillna(0).sum(), 3),
        "total_delta_sum": round(result_df["total_delta"].fillna(0).sum(), 3),
        "positive_total_delta_rows": int((result_df["total_delta"] > 0.009).fillna(False).sum()),
    }


def build_dispute_preview(result_df: pd.DataFrame, max_rows: int = 30) -> list[dict[str, Any]]:
    work = result_df.copy()
    work = work[work["total_delta"].notna()]
    work = work.sort_values(by="total_delta", ascending=False)
    cols = ["shipment_number", "recipient", "province", "billed_total", "expected_total", "total_delta", "best_contract"]
    cols = [c for c in cols if c in work.columns]
    return json_safe(work[cols].head(max_rows).to_dict(orient="records"))


def build_analysis_notes(expected_summary: dict[str, Any], dispute_preview: list[dict[str, Any]]) -> dict[str, str]:
    rows_total = expected_summary.get("rows_total", 0) or 0
    rows_over = expected_summary.get("positive_total_delta_rows", 0) or 0
    delta_total = expected_summary.get("total_delta_sum", 0) or 0

    if rows_total == 0:
        summary_text = "Non è stato possibile elaborare spedizioni valide."
    elif delta_total > 0.009:
        pct = round((rows_over / rows_total) * 100, 1) if rows_total else 0
        summary_text = f"L'analisi evidenzia un potenziale extra-costo di € {delta_total:.2f}. Le righe con scostamento positivo sono {rows_over} su {rows_total} ({pct}%)."
    elif delta_total < -0.009:
        summary_text = f"Il totale fatturato risulta inferiore al modello atteso di € {abs(delta_total):.2f}."
    else:
        summary_text = "Lo scostamento complessivo è molto contenuto."

    contestation_tip = "Per contestare BRT conviene esportare numero spedizione, totale fatturato, totale atteso, delta e logica tariffaria applicata, chiedendo verifica puntuale delle sole righe anomale."
    saving_tip = "Per ridurre gli scostamenti è utile trasmettere sempre peso reale, volume e colli in modo coerente, così da minimizzare errori su peso volumetrico, arrotondamenti e accessori."

    if dispute_preview:
        top = dispute_preview[0]
        if top.get("shipment_number"):
            contestation_tip += f" La prima spedizione da verificare può essere la {top['shipment_number']}."

    return {
        "summary_text": summary_text,
        "contestation_tip": contestation_tip,
        "saving_tip": saving_tip,
    }


# =========================================================
# EXCEL REPORT
# =========================================================

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(color="FFFFFF", bold=True)
THIN_WHITE = Side(style="thin", color="FFFFFF")
EURO_FMT = '_-* #,##0.00\\ "€"_-;\\-* #,##0.00\\ "€"_-;_-* "-"??\\ "€"_-;_-@_-'


def style_header_row(ws, row_num: int = 1) -> None:
    for cell in ws[row_num]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.border = Border(top=THIN_WHITE, bottom=THIN_WHITE)
        cell.alignment = Alignment(horizontal="center", vertical="center")


def autosize_worksheet(ws, min_width: int = 10, max_width: int = 16) -> None:
    for col_cells in ws.columns:
        col_letter = get_column_letter(col_cells[0].column)
        length = 0
        for cell in col_cells:
            if cell.value is not None:
                length = max(length, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = max(min_width, min(length + 2, max_width))


MONTH_SHEET_COLUMNS = [
    "spedizione", "prov", "peso", "volume", "porto_app", "porto_att",
    "L_app", "L_att", "f_app", "f_att", "s_app", "s_att",
    "A_app", "A_att", "j_app", "j_att", "i_app", "i_att",
    "O_app", "O_att", "P_app", "P_att", "c_app", "c_att",
    "Q_app", "Q_att", "K_app", "K_att", "J_app", "J_att",
    "S_app", "S_att", "I_app", "I_att", "*_app", "*_att",
    "a_app", "a_att", "Z_app", "Z_att", "tot_app", "tot_att", "delta",
]


def build_month_sheet_dataframe(result_df: pd.DataFrame) -> pd.DataFrame:
    rows = []
    accessory_codes = ["L", "f", "s", "A", "j", "i", "O", "P", "c", "Q", "K", "J", "S", "I", "*", "a", "Z"]

    for _, row in result_df.iterrows():
        billed_map = row.get("billed_accessories_by_code") or {}
        expected_map = row.get("expected_accessories_by_code") or {}

        out = {
            "spedizione": row.get("shipment_number"),
            "prov": row.get("province"),
            "peso": row.get("actual_weight"),
            "volume": row.get("volume_m3"),
            "porto_app": row.get("billed_freight"),
            "porto_att": row.get("expected_freight"),
        }

        for code in accessory_codes:
            out[f"{code}_app"] = billed_map.get(code, 0.0)
            out[f"{code}_att"] = expected_map.get(code, 0.0)

        out["tot_app"] = row.get("billed_total")
        out["tot_att"] = row.get("expected_total")
        out["delta"] = row.get("total_delta")
        rows.append(out)

    month_df = pd.DataFrame(rows)
    if month_df.empty:
        month_df = pd.DataFrame(columns=MONTH_SHEET_COLUMNS)
    else:
        for col in MONTH_SHEET_COLUMNS:
            if col not in month_df.columns:
                month_df[col] = None
        month_df = month_df[MONTH_SHEET_COLUMNS]
    return month_df


def apply_month_sheet_formats(ws) -> None:
    currency_cols = [5, 6] + list(range(7, 44))
    for row in range(2, ws.max_row + 1):
        for col_idx in currency_cols:
            ws.cell(row=row, column=col_idx).number_format = EURO_FMT
    autosize_worksheet(ws, min_width=8, max_width=14)


def build_excel_report(result_df: pd.DataFrame, output_path: str) -> None:
    wb = Workbook()
    wb.remove(wb.active)

    work = result_df.copy()
    work["month_label"] = work["month_label"].fillna("Senza_Data")

    # Riepilogo
    ws_summary = wb.create_sheet("Riepilogo")
    ws_summary.append(["Mese", "Delta"])
    style_header_row(ws_summary, 1)

    month_order = []
    try:
        month_order = sorted(work["month_label"].dropna().unique(), key=lambda x: pd.to_datetime(x.replace("_", " "), format="%B %Y", errors="coerce"))
    except Exception:
        month_order = list(work["month_label"].dropna().unique())

    if not month_order:
        month_order = ["Senza_Data"]

    month_total_rows = []
    for month_label in month_order:
        month_df = work[work["month_label"] == month_label].copy()
        delta_sum = round(month_df["total_delta"].fillna(0).sum(), 3)
        ws_summary.append([month_label.replace("_", " "), delta_sum])
        month_total_rows.append((month_label, month_df))

    total_row = ws_summary.max_row + 1
    ws_summary.cell(total_row, 2).value = f"=SUM(B2:B{total_row-1})"
    for row in range(2, total_row + 1):
        ws_summary.cell(row, 2).number_format = EURO_FMT
    autosize_worksheet(ws_summary, min_width=10, max_width=18)

    # Fogli mensili
    for month_label, month_df_source in month_total_rows:
        sheet_name = month_label[:31]
        ws = wb.create_sheet(sheet_name)
        month_df = build_month_sheet_dataframe(month_df_source)
        ws.append(list(month_df.columns))
        for _, row in month_df.iterrows():
            ws.append([row.get(col) for col in month_df.columns])

        # Riga totale finale
        total_sheet_row = ws.max_row + 1
        total_cols = ["AO", "AP", "AQ"]
        data_start_row = 2
        data_end_row = ws.max_row
        if data_end_row >= data_start_row:
            ws[f"AO{total_sheet_row}"] = f"=SUM(AO{data_start_row}:AO{data_end_row})"
            ws[f"AP{total_sheet_row}"] = f"=SUM(AP{data_start_row}:AP{data_end_row})"
            ws[f"AQ{total_sheet_row}"] = f"=SUM(AQ{data_start_row}:AQ{data_end_row})"

        style_header_row(ws, 1)
        apply_month_sheet_formats(ws)

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    wb.save(output_path)


# =========================================================
# HOME
# =========================================================

@app.get("/", response_class=HTMLResponse)
def home():
    return """
    <!DOCTYPE html>
    <html lang="it">
    <head>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
        <title>Controllo Fatture Corrieri</title>
        <style>
            body { font-family: Arial, sans-serif; max-width: 1200px; margin: 40px auto; padding: 20px; background: #f7f7f7; }
            .box { background: white; padding: 24px; border-radius: 12px; box-shadow: 0 2px 10px rgba(0,0,0,0.08); }
            .section { margin-bottom: 24px; padding: 16px; border: 1px solid #ddd; border-radius: 10px; background: #fafafa; }
            label { display: block; margin-bottom: 8px; font-weight: bold; }
            button { padding: 10px 16px; border: none; border-radius: 8px; cursor: pointer; background: #1f6feb; color: white; font-size: 15px; }
            button:hover { background: #1757ba; }
            input[type="file"] { margin-bottom: 12px; width: 100%; padding: 8px; box-sizing: border-box; }
            pre { background: #111; color: #eee; padding: 16px; border-radius: 10px; overflow: auto; white-space: pre-wrap; word-break: break-word; font-size: 13px; }
            .download-box { display: none; margin-bottom: 16px; padding: 14px; background: #e8f4ff; border: 1px solid #9ecbff; border-radius: 8px; }
            .download-btn { display: inline-block; margin-top: 8px; padding: 10px 16px; background: #1f6feb; color: white; text-decoration: none; border-radius: 8px; font-weight: bold; }
            .summary-card { background: white; border: 1px solid #ddd; border-radius: 10px; padding: 16px; margin-bottom: 16px; }
            .summary-table { width: 100%; border-collapse: collapse; margin-top: 10px; background: white; }
            .summary-table th, .summary-table td { border: 1px solid #ddd; padding: 8px 10px; text-align: left; font-size: 14px; }
            .summary-table th { background: #f0f4f8; }
            .summary-table td.num { text-align: right; white-space: nowrap; }
            .analysis-note { background: #fffdf2; border: 1px solid #f0d98a; border-radius: 10px; padding: 14px; margin-bottom: 16px; }
        </style>
    </head>
    <body>
        <div class="box">
            <h1>Controllo Fatture Corrieri</h1>

            <form id="analyzeForm">
                <div class="section">
                    <h2>Fattura</h2>
                    <label for="invoiceFile">Carica la fattura CSV / Excel / PDF</label>
                    <input id="invoiceFile" name="invoice_file" type="file" accept=".csv,.xlsx,.xls,.pdf" />
                </div>

                <div class="section">
                    <h2>Contratti / Tariffari PDF</h2>
                    <label for="contractPdf1">Carica il contratto PDF principale</label>
                    <input id="contractPdf1" name="contract_pdf_1" type="file" accept=".pdf" />
                    <label for="contractPdf2" style="margin-top:12px;">Carica il secondo contratto PDF (opzionale)</label>
                    <input id="contractPdf2" name="contract_pdf_2" type="file" accept=".pdf" />
                </div>

                <button type="submit">Analizza e genera report Excel</button>
            </form>

            <h2>Risultato</h2>

            <div id="downloadWrap" class="download-box">
                <strong>Report pronto</strong><br>
                <a id="downloadLink" href="#" target="_blank" class="download-btn">Scarica report Excel</a>
                <div id="reportIdBox"></div>
            </div>

            <div id="summaryBox"></div>
            <pre id="result">Nessun file caricato.</pre>
        </div>

        <script>
            const form = document.getElementById("analyzeForm");
            const invoiceFile = document.getElementById("invoiceFile");
            const contractPdf1 = document.getElementById("contractPdf1");
            const contractPdf2 = document.getElementById("contractPdf2");
            const result = document.getElementById("result");
            const downloadWrap = document.getElementById("downloadWrap");
            const downloadLink = document.getElementById("downloadLink");
            const reportIdBox = document.getElementById("reportIdBox");
            const summaryBox = document.getElementById("summaryBox");

            form.addEventListener("submit", async function (e) {
                e.preventDefault();

                const invoice = invoiceFile.files[0];
                const pdf1 = contractPdf1.files[0];
                const pdf2 = contractPdf2.files[0];

                if (!invoice || !pdf1) {
                    result.textContent = "Carica sia la fattura sia il PDF principale del contratto.";
                    return;
                }

                const formData = new FormData();
                formData.append("invoice_file", invoice);
                formData.append("contract_pdf_1", pdf1);
                if (pdf2) formData.append("contract_pdf_2", pdf2);

                result.textContent = "Analisi in corso...";
                summaryBox.innerHTML = "";
                downloadWrap.style.display = "none";

                try {
                    const response = await fetch(apiBase + "/analyze", {
                        method: "POST",
                        body: formData
                    });

                    const text = await response.text();
                    let data = null;

                    try {
                        data = JSON.parse(text);
                    } catch (e) {
                        throw new Error("Risposta non JSON dal backend: " + text);
                    }

                    if (!response.ok) {
                        throw new Error(data.error || JSON.stringify(data, null, 2));
                    }

                    const s = data.invoice_file?.expected_freight_summary || {};
                    const notes = data.analysis_notes || {};
                    const downloadUrl = apiBase + (data.report?.download_url || "");

                    showResult(`
                        <h3>Riepilogo analisi</h3>
                        <table class="totals">
                        <thead>
                            <tr>
                            <th>Voce</th>
                            <th>Totale fatturato BRT</th>
                            <th>Totale atteso</th>
                            <th>Delta</th>
                            </tr>
                        </thead>
                        <tbody>
                            <tr>
                            <td>Nolo</td>
                            <td class="num">${euro(s.billed_freight_total)}</td>
                            <td class="num">${euro(s.expected_freight_total)}</td>
                            <td class="num">${euro(s.freight_delta_total)}</td>
                            </tr>
                            <tr>
                            <td>Totale imponibile</td>
                            <td class="num">${euro(s.billed_total_sum)}</td>
                            <td class="num">${euro(s.expected_total_sum)}</td>
                            <td class="num">${euro(s.total_delta_sum)}</td>
                            </tr>
                        </tbody>
                        </table>

                        <p><b>Spedizioni analizzate:</b> ${s.rows_total || 0}</p>
                        <p><b>Commento:</b> ${notes.summary_text || "-"}</p>
                        <p><b>Contestazione:</b> ${notes.contestation_tip || "-"}</p>
                        <p><b>Ottimizzazione:</b> ${notes.saving_tip || "-"}</p>

                        <a class="download" href="${downloadUrl}" target="_blank" rel="noopener noreferrer">Scarica report Excel</a>
                    `);

                    } catch (error) {
                    showError(error.message || String(error));
                    }
                    let html = `
                        <div class="summary-card">
                            <h3>Profilo cliente</h3>
                            <b>Tier:</b> ${p.tier ?? "-"}<br>
                            <b>Prezzo:</b> ${p.pricing ?? "-"}<br>
                            <b>Righe analizzate:</b> ${p.rows_analyzed ?? 0}<br>
                            <b>Contratti caricati:</b> ${p.contracts_count ?? 1}
                        </div>

                        <div class="summary-card">
                            <h3>Totali</h3>
                            <table class="summary-table">
                                <thead>
                                    <tr>
                                        <th>Voce</th>
                                        <th>Totale fatturato BRT</th>
                                        <th>Totale atteso</th>
                                        <th>Delta</th>
                                    </tr>
                                </thead>
                                <tbody>
                                    <tr>
                                        <td>Nolo</td>
                                        <td class="num">€ ${Number(s.billed_freight_total || 0).toFixed(2)}</td>
                                        <td class="num">€ ${Number(s.expected_freight_total || 0).toFixed(2)}</td>
                                        <td class="num">€ ${Number(s.freight_delta_total || 0).toFixed(2)}</td>
                                    </tr>
                                    <tr>
                                        <td>Totale</td>
                                        <td class="num">€ ${Number(s.billed_total_sum || 0).toFixed(2)}</td>
                                        <td class="num">€ ${Number(s.expected_total_sum || 0).toFixed(2)}</td>
                                        <td class="num">€ ${Number(s.total_delta_sum || 0).toFixed(2)}</td>
                                    </tr>
                                </tbody>
                            </table>
                        </div>

                        <div class="analysis-note">
                            <h3>Commento automatico</h3>
                            <div><b>Analisi:</b> ${notes.summary_text ?? "-"}</div>
                            <div style="margin-top:8px;"><b>Contestazione:</b> ${notes.contestation_tip ?? "-"}</div>
                            <div style="margin-top:8px;"><b>Ottimizzazione:</b> ${notes.saving_tip ?? "-"}</div>
                        </div>

                        <div class="summary-card">
                            <h3>Top anomalie</h3>
                            ${
                                top.length === 0
                                ? "<div>Nessuna anomalia significativa trovata.</div>"
                                : `<table class="summary-table">
                                    <thead>
                                        <tr>
                                            <th>Spedizione</th>
                                            <th>Destinatario</th>
                                            <th>Totale fatturato BRT</th>
                                            <th>Totale atteso</th>
                                            <th>Delta</th>
                                        </tr>
                                    </thead>
                                    <tbody>
                                        ${top.slice(0, 10).map(r => `
                                            <tr>
                                                <td>${r.shipment_number ?? ""}</td>
                                                <td>${r.recipient ?? ""}</td>
                                                <td class="num">€ ${Number(r.billed_total || 0).toFixed(2)}</td>
                                                <td class="num">€ ${Number(r.expected_total || 0).toFixed(2)}</td>
                                                <td class="num">€ ${Number(r.total_delta || 0).toFixed(2)}</td>
                                            </tr>
                                        `).join("")}
                                    </tbody>
                                </table>`
                            }
                        </div>
                    `;

                    summaryBox.innerHTML = html;
                    result.textContent = JSON.stringify(data, null, 2);
                } catch (error) {
                    result.textContent = "Errore fetch: " + error;
                }
            });
        </script>
    </body>
    </html>
    """


@app.get("/health")
def health():
    return {"status": "ok"}


@app.get("/download-report/{report_id}")
def download_report(report_id: str):
    reports_dir = os.path.join(os.getcwd(), "generated_reports")
    file_path = os.path.join(reports_dir, f"{report_id}.xlsx")

    if not os.path.exists(file_path):
        return JSONResponse(status_code=404, content={"error": "Report non trovato."})

    return FileResponse(
        path=file_path,
        filename=f"controllo_fatture_{report_id}.xlsx",
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.post("/analyze")
async def analyze(
    invoice_file: UploadFile = File(...),
    contract_pdf_1: UploadFile = File(...),
    contract_pdf_2: Optional[UploadFile] = File(None),
):
    try:
        invoice_contents = await invoice_file.read()
        pdf_contents_1 = await contract_pdf_1.read()
        pdf_contents_2 = await contract_pdf_2.read() if contract_pdf_2 is not None else None

        if not invoice_contents:
            return JSONResponse(status_code=400, content={"error": "La fattura è vuota."})
        if not pdf_contents_1:
            return JSONResponse(status_code=400, content={"error": "Il PDF principale è vuoto."})

        invoice_df_raw = load_invoice_dataframe(invoice_contents, invoice_file.filename).fillna("")
        invoice_original_columns = [str(c) for c in invoice_df_raw.columns]
        invoice_df, invoice_mapping = normalize_dataframe_columns(invoice_df_raw)

        invoice_type = "invoice_pdf_like" if ((invoice_file.filename or "").lower().endswith(".pdf")) else classify_invoice_file(invoice_df)
        if invoice_type not in {"invoice_like", "invoice_pdf_like"}:
            return JSONResponse(status_code=400, content={"error": f"Il file fattura non sembra un file BRT valido. file_type rilevato: {invoice_type}"})

        invoice_fields = detect_invoice_fields(invoice_df)

        rows_count = int(len(invoice_df))
        has_second_contract = pdf_contents_2 is not None and len(pdf_contents_2) > 0
        shipments_volume = infer_shipments_volume_from_rows(rows_count)
        client_tier = classify_client_auto(rows_count, has_second_contract)
        pricing = get_pricing(client_tier)

        pdf_pages_1 = extract_pdf_text_by_page(pdf_contents_1)
        pdf_summary_1 = summarize_pdf(pdf_pages_1)
        pdf_relevant_lines_1 = find_relevant_pdf_lines(pdf_pages_1)
        contract_parsed_1 = parse_contract(pdf_pages_1)

        contract_parsed_2: dict[str, Any] = {
            "model_info": {
                "contract_model_detected": None,
                "recognition_confidence": None,
                "analysis_mode": None,
                "requires_user_configuration": False,
                "requires_operator_review": False,
                "questions_for_user": [],
            },
            "parsed_tariff_table": None,
            "parsed_rules": {},
            "volumetric_ratio": 200,
        }
        pdf_summary_2 = None
        pdf_relevant_lines_2: list[dict[str, Any]] = []

        if pdf_contents_2:
            pdf_pages_2 = extract_pdf_text_by_page(pdf_contents_2)
            pdf_summary_2 = summarize_pdf(pdf_pages_2)
            pdf_relevant_lines_2 = find_relevant_pdf_lines(pdf_pages_2)
            contract_parsed_2 = parse_contract(pdf_pages_2)

        df_c1 = build_expected_freight_dataframe_by_contract(invoice_df, invoice_fields, contract_parsed_1, pricing_mode="strict_contract").copy()
        df_c1 = df_c1.rename(columns={
            "expected_freight": "expected_freight_c1",
            "freight_delta": "freight_delta_c1",
            "expected_total": "expected_total_c1",
            "total_delta": "total_delta_c1",
            "expected_accessories_total": "expected_accessories_total_c1",
            "billed_accessories_total": "billed_accessories_total_c1",
            "billed_accessories_by_code": "billed_accessories_by_code_c1",
            "expected_accessories_by_code": "expected_accessories_by_code_c1",
        })

        merged_df = df_c1.copy()

        second_contract_automatic = (
            contract_parsed_2["model_info"]["analysis_mode"] == "automatic"
            and contract_parsed_2["parsed_tariff_table"]
        )

        if second_contract_automatic:
            df_c2 = build_expected_freight_dataframe_by_contract(invoice_df, invoice_fields, contract_parsed_2, pricing_mode="strict_contract").copy()
            df_c2 = df_c2.rename(columns={
                "expected_freight": "expected_freight_c2",
                "freight_delta": "freight_delta_c2",
                "expected_total": "expected_total_c2",
                "total_delta": "total_delta_c2",
                "expected_accessories_total": "expected_accessories_total_c2",
                "billed_accessories_total": "billed_accessories_total_c2",
                "billed_accessories_by_code": "billed_accessories_by_code_c2",
                "expected_accessories_by_code": "expected_accessories_by_code_c2",
            })

            merged_df = merged_df.merge(
                df_c2[[
                    "shipment_number",
                    "expected_freight_c2", "freight_delta_c2",
                    "expected_total_c2", "total_delta_c2",
                    "expected_accessories_total_c2",
                    "billed_accessories_by_code_c2", "expected_accessories_by_code_c2",
                ]],
                on="shipment_number",
                how="left",
            )
        else:
            merged_df["expected_freight_c2"] = None
            merged_df["freight_delta_c2"] = None
            merged_df["expected_total_c2"] = None
            merged_df["total_delta_c2"] = None
            merged_df["expected_accessories_total_c2"] = None
            merged_df["billed_accessories_by_code_c2"] = None
            merged_df["expected_accessories_by_code_c2"] = None

        def choose_best_contract(row: pd.Series) -> str:
            t1 = row.get("expected_total_c1") if pd.notna(row.get("expected_total_c1")) else None
            t2 = row.get("expected_total_c2") if pd.notna(row.get("expected_total_c2")) else None
            if t1 is None and t2 is None:
                return "undetermined"
            if t1 is not None and t2 is None:
                return "contract_1"
            if t2 is not None and t1 is None:
                return "contract_2"
            if t1 < t2:
                return "contract_1"
            if t2 < t1:
                return "contract_2"
            return "contract_1"

        merged_df["best_contract"] = merged_df.apply(choose_best_contract, axis=1)

        def pick_by_best(row: pd.Series, field_c1: str, field_c2: str):
            if row["best_contract"] == "contract_1":
                return row.get(field_c1)
            if row["best_contract"] == "contract_2":
                return row.get(field_c2)
            return None

        merged_df["expected_freight"] = merged_df.apply(lambda r: pick_by_best(r, "expected_freight_c1", "expected_freight_c2"), axis=1)
        merged_df["freight_delta"] = merged_df.apply(lambda r: pick_by_best(r, "freight_delta_c1", "freight_delta_c2"), axis=1)
        merged_df["expected_total"] = merged_df.apply(lambda r: pick_by_best(r, "expected_total_c1", "expected_total_c2"), axis=1)
        merged_df["total_delta"] = merged_df.apply(lambda r: pick_by_best(r, "total_delta_c1", "total_delta_c2"), axis=1)
        merged_df["expected_accessories_total"] = merged_df.apply(lambda r: pick_by_best(r, "expected_accessories_total_c1", "expected_accessories_total_c2"), axis=1)
        merged_df["billed_accessories_by_code"] = merged_df["billed_accessories_by_code_c1"]
        merged_df["expected_accessories_by_code"] = merged_df.apply(lambda r: pick_by_best(r, "expected_accessories_by_code_c1", "expected_accessories_by_code_c2"), axis=1)

        expected_result_df = merged_df
        expected_summary = summarize_expected_freight_analysis(expected_result_df)
        dispute_preview = build_dispute_preview(expected_result_df, max_rows=30)
        analysis_notes = build_analysis_notes(expected_summary, dispute_preview)

        report_id = str(uuid.uuid4())
        reports_dir = os.path.join(os.getcwd(), "generated_reports")
        report_path = os.path.join(reports_dir, f"{report_id}.xlsx")
        build_excel_report(expected_result_df, report_path)

        response = {
            "invoice_file": {
                "filename": invoice_file.filename,
                "file_type": invoice_type,
                "rows": int(len(invoice_df)),
                "columns_count": int(len(invoice_df.columns)),
                "original_columns": invoice_original_columns,
                "normalized_columns": list(invoice_df.columns),
                "column_mapping": invoice_mapping,
                "detected_fields": invoice_fields,
                "invoice_summary": summarize_invoice_file(invoice_df),
                "invoice_preview": build_invoice_preview(invoice_df, invoice_fields, max_rows=15),
                "expected_freight_summary": expected_summary,
                "dispute_preview": dispute_preview,
            },
            "client_profile": {
                "tier": client_tier,
                "pricing": pricing,
                "contracts_count": 2 if has_second_contract else 1,
                "shipments_volume": shipments_volume,
                "rows_analyzed": rows_count,
            },
            "analysis_notes": analysis_notes,
            "contract_pdfs": {
                "primary": {
                    "filename": contract_pdf_1.filename,
                    "summary": pdf_summary_1,
                    "relevant_lines_count": len(pdf_relevant_lines_1),
                    "relevant_lines_preview": pdf_relevant_lines_1[:100],
                    "contract_model_detected": contract_parsed_1["model_info"]["contract_model_detected"],
                    "recognition_confidence": contract_parsed_1["model_info"]["recognition_confidence"],
                    "analysis_mode": contract_parsed_1["model_info"]["analysis_mode"],
                },
                "secondary": {
                    "filename": contract_pdf_2.filename if contract_pdf_2 else None,
                    "summary": pdf_summary_2,
                    "relevant_lines_count": len(pdf_relevant_lines_2),
                    "relevant_lines_preview": pdf_relevant_lines_2[:100],
                    "contract_model_detected": contract_parsed_2["model_info"]["contract_model_detected"],
                    "recognition_confidence": contract_parsed_2["model_info"]["recognition_confidence"],
                    "analysis_mode": contract_parsed_2["model_info"]["analysis_mode"],
                },
            },
            "report": {
                "report_id": report_id,
                "download_url": f"/download-report/{report_id}",
            },
        }

        return JSONResponse(content=json_safe(response))

    except Exception as exc:
        return JSONResponse(status_code=500, content={"error": str(exc)})

from fastapi.middleware.cors import CORSMiddleware

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],  # poi lo restringiamo
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)