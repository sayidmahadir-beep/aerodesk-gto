# flight_document_cadangan.py
# ============================================================
# FLIGHT DOCUMENT CADANGAN - AUTO V4 BACKUP AWC
# ============================================================

from __future__ import annotations

import base64
import html
import io
import os
import re
from datetime import date, datetime, timezone
from pathlib import Path

import matplotlib.pyplot as plt
from matplotlib.backends.backend_pdf import PdfPages
from PIL import Image
import pandas as pd
import requests
import streamlit as st
import urllib3

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

try:
    from docx import Document
    from docx.enum.section import WD_ORIENT, WD_SECTION
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Inches, Pt, RGBColor
    DOCX_AVAILABLE = True
except Exception:
    DOCX_AVAILABLE = False

try:
    from . import common as _common
except Exception:
    _common = None


# ------------------------------------------------------------
# SOURCES
# ------------------------------------------------------------
AWC_METAR_API = "https://aviationweather.gov/api/data/metar"
AWC_TAF_API = "https://aviationweather.gov/api/data/taf"
AWC_FAX_BASE = "https://aviationweather.gov/data/products/fax"
BMKG_SATELLITE_URL = "https://inderaja.bmkg.go.id/IMAGE/HIMA/H08_EH_Indonesia.png"
BMKG_MEDIUM_SIGWX_PAGE = "https://web-aviation.bmkg.go.id/web/sigwx_medium_level.php"
BMKG_SATU_LOGIN_URL = "https://bmkgsatu.bmkg.go.id/api/v21/user/session/login"
BMKG_SATU_GTS_URL = "https://bmkgsatu.bmkg.go.id/api/v21/gts/entry"
BMKG_SATU_TAF_TYPE_CANDIDATES = ("taf", "tafor", "aerodrome")

BMKG_MEDIUM_SIGWX_TEMPLATE = (
    "https://web-aviation.bmkg.go.id/model/mediumsigwx/{ym}/{filename}.jpeg?id=2527864"
)
AWC_HIGH_SIGWX_URL = "https://aviationweather.gov/data/products/fax/F24_sigwx_hi_e.gif"

REQUEST_TIMEOUT = 30
USER_AGENT = "BMKG-Gorontalo-Flight-Document/4.0"

KOP_SURAT_CANDIDATES = [
    "kop_surat.png",
    "kop_surat.jpg",
    "kop_surat.jpeg",
]

WIND_TEMP_LEVELS = [50, 100, 180, 240, 300, 340, 390]
WIND_TEMP_FCST_HOURS = [6, 12, 18, 24, 30, 36]
WIND_TEMP_AREA = "e"

QUICK_AIRLINES = [
    "Garuda Indonesia",
    "Lion Air",
    "Batik Air",
    "Rimbun",
    "Wings Air",
    "Susi Air",
]
QUICK_FLIGHT_NOS = [
    "GA-645",
    "JT-793",
    "ID-6243",
]

FALLBACK_FORECASTERS = [
    "Arimi Pratiwi",
    "Frankie Rizky Stevent",
    "Hani Setyaning Rahayu",
    "Naufal Pramudya Irawan",
    "Nike Noermasari",
    "Rinaldi",
    "Riri Febriani",
    "Roni Ridwan",
    "Sayid Mahadir",
    "Supandi Nikolas",
    "Virginia Rumimpunu",
    "Wisnu Wijaksana",
    "Arinta",
]

FALLBACK_AIRPORTS = [
    {"ident": "WAMG", "icao": "WAMG", "iata": "GTO", "name": "Djalaluddin Airport", "municipality": "Gorontalo"},
    {"ident": "WAFZ", "icao": "WAFZ", "iata": "PHW", "name": "Panua Pohuwato Airport", "municipality": "Pohuwato"},
    {"ident": "WAAA", "icao": "WAAA", "iata": "UPG", "name": "Sultan Hasanuddin International Airport", "municipality": "Makassar"},
    {"ident": "WAMM", "icao": "WAMM", "iata": "MDC", "name": "Sam Ratulangi International Airport", "municipality": "Manado"},
    {"ident": "WAFW", "icao": "WAFW", "iata": "LUW", "name": "Luwuk Bubung Airport", "municipality": "Luwuk"},
    {"ident": "WAFF", "icao": "WAFF", "iata": "PLW", "name": "Mutiara SIS Al-Jufri Airport", "municipality": "Palu"},
    {"ident": "WALL", "icao": "WALL", "iata": "BPN", "name": "Sultan Aji Muhammad Sulaiman Sepinggan International Airport", "municipality": "Balikpapan"},
    {"ident": "WAWW", "icao": "WAWW", "iata": "KDI", "name": "Haluoleo Airport", "municipality": "Kendari"},
    {"ident": "WARR", "icao": "WARR", "iata": "SUB", "name": "Juanda International Airport", "municipality": "Surabaya"},
    {"ident": "WIII", "icao": "WIII", "iata": "CGK", "name": "Soekarno-Hatta International Airport", "municipality": "Jakarta"},
    {"ident": "WADD", "icao": "WADD", "iata": "DPS", "name": "I Gusti Ngurah Rai International Airport", "municipality": "Denpasar"},
    {"ident": "WADL", "icao": "WADL", "iata": "LOP", "name": "Lombok International Airport", "municipality": "Lombok"},
    {"ident": "WICC", "icao": "WICC", "iata": "BDO", "name": "Husein Sastranegara International Airport", "municipality": "Bandung"},
    {"ident": "WITT", "icao": "WITT", "iata": "BTJ", "name": "Sultan Iskandar Muda International Airport", "municipality": "Banda Aceh"},
    {"ident": "WIMM", "icao": "WIMM", "iata": "KNO", "name": "Kualanamu International Airport", "municipality": "Medan"},
    {"ident": "WIDD", "icao": "WIDD", "iata": "BTH", "name": "Hang Nadim International Airport", "municipality": "Batam"},
]


# ------------------------------------------------------------
# HTTP / TEXT HELPERS
# ------------------------------------------------------------
def _headers() -> dict[str, str]:
    return {
        "User-Agent": USER_AGENT,
        "Accept": "application/json,text/plain,image/avif,image/webp,image/apng,image/*,*/*;q=0.8",
    }


def _http_get(url: str, *, params: dict | None = None, headers: dict | None = None) -> requests.Response:
    req_headers = headers or _headers()
    try:
        response = requests.get(
            url,
            params=params,
            headers=req_headers,
            timeout=REQUEST_TIMEOUT,
        )
    except requests.exceptions.SSLError:
        response = requests.get(
            url,
            params=params,
            headers=req_headers,
            timeout=REQUEST_TIMEOUT,
            verify=False,
        )
    response.raise_for_status()
    return response


def _http_post(url: str, *, json_body: dict | None = None, headers: dict | None = None) -> requests.Response:
    req_headers = headers or _headers()
    try:
        response = requests.post(
            url,
            json=json_body,
            headers=req_headers,
            timeout=REQUEST_TIMEOUT,
        )
    except requests.exceptions.SSLError:
        response = requests.post(
            url,
            json=json_body,
            headers=req_headers,
            timeout=REQUEST_TIMEOUT,
            verify=False,
        )
    response.raise_for_status()
    return response


def _safe_str(value) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    return "" if text.lower() in {"nan", "none"} else text


def _normalize_text(value: str) -> str:
    value = _safe_str(value).lower()
    value = re.sub(r"[^a-z0-9]+", " ", value)
    return re.sub(r"\s+", " ", value).strip()


def _wrap_text(text: str, width: int = 105) -> list[str]:
    text = str(text or "-")
    lines: list[str] = []
    for raw_line in text.splitlines() or ["-"]:
        words = raw_line.split()
        if not words:
            lines.append("")
            continue
        current = ""
        for word in words:
            candidate = f"{current} {word}".strip()
            if len(candidate) <= width:
                current = candidate
            else:
                if current:
                    lines.append(current)
                current = word
        if current:
            lines.append(current)
    return lines or ["-"]


def _unique(items: list[str]) -> list[str]:
    result: list[str] = []
    seen = set()
    for item in items:
        item = _safe_str(item)
        if item and item not in seen:
            result.append(item)
            seen.add(item)
    return result


# ------------------------------------------------------------
# FORECASTER LIST
# ------------------------------------------------------------
def _get_forecaster_options() -> list[str]:
    candidates = []
    if _common is not None:
        for attr in (
            "DAFTAR_FORECASTER",
            "FORECASTER_OPTIONS",
            "FORECASTER_LIST",
            "LIST_FORECASTER",
            "NAMA_FORECASTER",
        ):
            value = getattr(_common, attr, None)
            if isinstance(value, (list, tuple, set)):
                candidates.extend(str(x).strip() for x in value if str(x).strip())

    candidates.extend(FALLBACK_FORECASTERS)
    return _unique(candidates)


# ------------------------------------------------------------
# AIRPORT CATALOG - INDONESIA
# ------------------------------------------------------------
@st.cache_data(ttl=24 * 60 * 60, show_spinner=False)
def load_indonesia_airports() -> tuple[list[dict], str | None]:
    """Ambil daftar airport Indonesia dari OurAirports (mirror GitHub + situs utama)."""
    urls = [
        "https://davidmegginson.github.io/ourairports-data/airports.csv",
        "https://ourairports.com/data/airports.csv",
    ]
    last_err = None
    for url in urls:
        try:
            response = _http_get(url)
            df = pd.read_csv(io.BytesIO(response.content), low_memory=False)
            if "iso_country" not in df.columns:
                raise ValueError("Kolom iso_country tidak ditemukan pada airports.csv")

            df = df[df["iso_country"].astype(str).str.upper().eq("ID")].copy()
            if "type" in df.columns:
                df = df[~df["type"].astype(str).str.lower().eq("closed_airport")]

            rows: list[dict] = []
            for _, r in df.iterrows():
                icao = _safe_str(r.get("icao_code")) or _safe_str(r.get("gps_code")) or _safe_str(r.get("ident"))
                ident = _safe_str(r.get("ident")) or icao
                if not ident:
                    continue
                rows.append(
                    {
                        "ident": ident,
                        "icao": icao,
                        "iata": _safe_str(r.get("iata_code")),
                        "name": _safe_str(r.get("name")) or ident,
                        "municipality": _safe_str(r.get("municipality")),
                        "type": _safe_str(r.get("type")),
                        "scheduled_service": _safe_str(r.get("scheduled_service")),
                    }
                )

            if not rows:
                raise ValueError("Tidak ada airport Indonesia yang berhasil dimuat.")

            rows.sort(key=lambda x: (_normalize_text(x["name"]), x["icao"], x["iata"]))
            return rows, None
        except Exception as exc:
            last_err = exc

    return FALLBACK_AIRPORTS, f"Katalog airport Indonesia gagal dimuat; memakai daftar cadangan. Detail: {last_err}"


def _airport_label(a: dict) -> str:
    codes = _unique([a.get("icao", ""), a.get("iata", "")])
    code_text = "/".join(codes) if codes else a.get("ident", "-")
    muni = f" — {a['municipality']}" if _safe_str(a.get("municipality")) else ""
    return f"{code_text} — {a.get('name', a.get('ident', '-'))}{muni}"


def _filter_airports(airports: list[dict], query: str) -> list[dict]:
    q = _normalize_text(query)
    if not q:
        return airports
    parts = q.split()

    def match(a: dict) -> bool:
        hay = _normalize_text(
            " ".join(
                [
                    a.get("ident", ""),
                    a.get("icao", ""),
                    a.get("iata", ""),
                    a.get("name", ""),
                    a.get("municipality", ""),
                ]
            )
        )
        return all(part in hay for part in parts)

    return [a for a in airports if match(a)]


def _airport_by_value(airports: list[dict], value: str) -> dict | None:
    for a in airports:
        if value in {a.get("ident"), a.get("icao"), a.get("iata")}:
            return a
        if value == _airport_label(a):
            return a
    return None


# ------------------------------------------------------------
# BMKG SATU LOGIN + GTS METAR / TAF
# ------------------------------------------------------------
def _parse_expiry(value: str | None):
    if not value:
        return None
    try:
        return datetime.fromisoformat(str(value).replace("Z", "+00:00"))
    except Exception:
        return None


def _bmkg_satu_token_valid() -> bool:
    token = _safe_str(st.session_state.get("fdc_bmkg_satu_token"))
    if not token:
        return False
    exp = _parse_expiry(st.session_state.get("fdc_bmkg_satu_exp"))
    if exp is None:
        return True
    return datetime.now(timezone.utc) < exp - pd.Timedelta(seconds=60).to_pytimedelta()


def login_bmkg_satu(username: str, password: str) -> tuple[str | None, str | None, str | None]:
    username = _safe_str(username)
    password = _safe_str(password)
    if not username or not password:
        return None, None, "Username/password BMKG Satu belum diisi."

    if _bmkg_satu_token_valid():
        token = _safe_str(st.session_state.get("fdc_bmkg_satu_token"))
        return token, _safe_str(st.session_state.get("fdc_bmkg_satu_exp")) or None, None

    try:
        response = _http_post(
            BMKG_SATU_LOGIN_URL,
            json_body={"username": username, "password": password},
            headers={
                **_headers(),
                "Content-Type": "application/json",
                "Origin": "https://bmkgsatu.bmkg.go.id",
                "Referer": "https://bmkgsatu.bmkg.go.id/",
            },
        )
        payload = response.json()
        data = payload.get("data") if isinstance(payload, dict) else None
        token = _safe_str(data.get("token")) if isinstance(data, dict) else ""
        exp = _safe_str(data.get("exp")) if isinstance(data, dict) else ""
        if not token:
            return None, None, "Login BMKG Satu berhasil tetapi token tidak ditemukan pada response."

        st.session_state["fdc_bmkg_satu_token"] = token
        st.session_state["fdc_bmkg_satu_exp"] = exp
        return token, exp or None, None
    except Exception as exc:
        return None, None, f"Login BMKG Satu gagal: {exc}"


def _extract_gts_raw(rec) -> str:
    if isinstance(rec, dict):
        preferred = (
            "sandi", "message", "raw", "raw_message", "raw_text", "text",
            "content", "value", "body"
        )
        for key in preferred:
            value = _safe_str(rec.get(key))
            if value and ("METAR" in value.upper() or "SPECI" in value.upper() or "TAF" in value.upper()):
                return value
        for key in ("data", "record", "attributes", "message_data"):
            nested = rec.get(key)
            found = _extract_gts_raw(nested)
            if found:
                return found
    elif isinstance(rec, list):
        for item in rec:
            found = _extract_gts_raw(item)
            if found:
                return found
    elif isinstance(rec, str):
        upper = rec.upper()
        if "METAR" in upper or "SPECI" in upper or "TAF" in upper:
            return rec.strip()
    return ""


def _extract_gts_icao(rec, raw: str = "") -> str:
    raw = _safe_str(raw).upper()
    match = re.search(r"\b(?:METAR|SPECI)\s+([A-Z0-9]{4})\b", raw)
    if not match:
        match = re.search(r"\bTAF(?:\s+AMD|\s+COR)?\s+([A-Z0-9]{4})\b", raw)
    if match:
        return match.group(1)

    if isinstance(rec, dict):
        for key in ("cccc", "icao", "icao_code", "icao_id", "station_icao", "stationId", "airport"):
            value = _safe_str(rec.get(key)).upper()
            if re.fullmatch(r"[A-Z0-9]{4}", value):
                return value
        for key in ("station", "data", "record", "attributes"):
            nested = rec.get(key)
            found = _extract_gts_icao(nested, raw)
            if found:
                return found
    return ""


def _extract_gts_timestamp(rec):
    if not isinstance(rec, dict):
        return None
    for key in (
        "data_timestamp", "timestamp", "dataTime", "datetime", "date_time",
        "received_timestamp", "received_at", "created_at", "updated_at",
    ):
        value = _safe_str(rec.get(key))
        parsed = _parse_expiry(value)
        if parsed:
            return parsed
    for key in ("data", "record", "attributes"):
        nested = rec.get(key)
        parsed = _extract_gts_timestamp(nested) if isinstance(nested, dict) else None
        if parsed:
            return parsed
    return None


def _gts_data_records(payload) -> list[dict]:
    if isinstance(payload, dict):
        data = payload.get("data")
        if isinstance(data, list):
            return [x for x in data if isinstance(x, dict)]
        if isinstance(data, dict):
            for key in ("data", "records", "items", "results"):
                items = data.get(key)
                if isinstance(items, list):
                    return [x for x in items if isinstance(x, dict)]
            return [data]
        for key in ("records", "items", "results"):
            items = payload.get(key)
            if isinstance(items, list):
                return [x for x in items if isinstance(x, dict)]
    elif isinstance(payload, list):
        return [x for x in payload if isinstance(x, dict)]
    return []


def _fetch_bmkg_satu_type(
    token: str,
    type_message: str,
    issue_date: date,
    target_icaos: set[str],
) -> tuple[dict[str, str], list[str]]:
    start = 0
    size = 100
    latest: dict[str, tuple[datetime | None, str]] = {}
    errors: list[str] = []
    date_from = f"{issue_date:%Y-%m-%d}T00:00:00Z"
    date_to = f"{issue_date:%Y-%m-%d}T23:59:59Z"

    for _page in range(20):
        params = {
            "start": start,
            "size": size,
            "type_message": type_message,
            "date_from": date_from,
            "date_to": date_to,
            "order_by": "data_timestamp",
            "is_order_by_asc": "false",
        }
        req_headers = {
            **_headers(),
            "Authorization": f"Bearer {token}",
            "Origin": "https://bmkgsatu.bmkg.go.id",
            "Referer": "https://bmkgsatu.bmkg.go.id/extractgts",
        }
        try:
            try:
                response = requests.get(
                    BMKG_SATU_GTS_URL,
                    params=params,
                    headers=req_headers,
                    timeout=REQUEST_TIMEOUT,
                )
            except requests.exceptions.SSLError:
                response = requests.get(
                    BMKG_SATU_GTS_URL,
                    params=params,
                    headers=req_headers,
                    timeout=REQUEST_TIMEOUT,
                    verify=False,
                )
            if response.status_code == 204:
                break
            response.raise_for_status()
            payload = response.json()
            records = _gts_data_records(payload)
            if not records:
                break

            for rec in records:
                raw = _extract_gts_raw(rec)
                if not raw:
                    continue
                icao = _extract_gts_icao(rec, raw)
                if icao not in target_icaos:
                    continue
                ts = _extract_gts_timestamp(rec)
                current = latest.get(icao)
                if current is None or (ts is not None and (current[0] is None or ts > current[0])):
                    latest[icao] = (ts, raw)

            if target_icaos and target_icaos.issubset(latest.keys()):
                break
            if len(records) < size:
                break
            start += size
        except Exception as exc:
            errors.append(f"BMKG Satu {type_message.upper()}: {exc}")
            break

    return {icao: raw for icao, (_ts, raw) in latest.items()}, errors


def fetch_bmkg_satu_metar_taf(
    icaos: list[str],
    issue_date: date,
    username: str,
    password: str,
) -> tuple[dict[str, dict], list[str]]:
    clean_ids = {
        str(x).upper().strip()
        for x in icaos
        if re.fullmatch(r"[A-Z0-9]{4}", str(x).upper().strip())
    }
    result = {
        icao: {
            "icao": icao,
            "metar": "",
            "taf": "",
            "metar_source": "BMKG Satu",
            "taf_source": "BMKG Satu",
        }
        for icao in clean_ids
    }
    errors: list[str] = []
    if not clean_ids:
        return result, errors

    token, _exp, login_err = login_bmkg_satu(username, password)
    if login_err:
        return result, [login_err]

    metar_map, metar_errors = _fetch_bmkg_satu_type(token, "metar", issue_date, clean_ids)
    errors.extend(metar_errors)
    for icao, raw in metar_map.items():
        result[icao]["metar"] = raw

    taf_map: dict[str, str] = {}
    taf_found = False
    for taf_type in BMKG_SATU_TAF_TYPE_CANDIDATES:
        candidate, taf_errors = _fetch_bmkg_satu_type(token, taf_type, issue_date, clean_ids)
        if taf_errors and not taf_map:
            errors.extend(taf_errors)
        if candidate:
            taf_map = candidate
            taf_found = True
            break
    if not taf_found:
        errors.append("BMKG Satu TAF: data TAF tidak ditemukan dari type_message yang dicoba (taf/tafor/aerodrome).")
    for icao, raw in taf_map.items():
        result[icao]["taf"] = raw

    return result, errors


# ------------------------------------------------------------
# AWC METAR / TAF API
# ------------------------------------------------------------
def _records_from_json(payload) -> list[dict]:
    if isinstance(payload, dict):
        for key in ("data", "results", "records"):
            if isinstance(payload.get(key), list):
                return payload[key]
        if any(k in payload for k in ("icaoId", "rawOb", "rawTAF", "station")):
            return [payload]
    if isinstance(payload, list):
        return payload
    return []


def _record_icao(rec: dict) -> str:
    station = rec.get("station") if isinstance(rec.get("station"), dict) else {}
    return (
        _safe_str(rec.get("icaoId"))
        or _safe_str(rec.get("stationId"))
        or _safe_str(rec.get("icao"))
        or _safe_str(station.get("icaoId"))
    ).upper()


def _record_raw(rec: dict, keys: tuple[str, ...]) -> str:
    for key in keys:
        value = _safe_str(rec.get(key))
        if value:
            return value
    return ""


def fetch_awc_metar_taf(icaos: list[str]) -> tuple[dict[str, dict], list[str]]:
    clean_ids = _unique(
        [
            str(x).upper().strip()
            for x in icaos
            if re.fullmatch(r"[A-Z0-9]{4}", str(x).upper().strip())
        ]
    )
    if not clean_ids:
        return {}, []

    result = {
        icao: {
            "icao": icao,
            "metar": "",
            "taf": "",
            "metar_source": "Belum tersedia",
            "taf_source": "Belum tersedia",
        }
        for icao in clean_ids
    }
    errors: list[str] = []
    joined = ",".join(clean_ids)

    # METAR
    try:
        response = _http_get(
            AWC_METAR_API,
            params={"ids": joined, "format": "json"},
        )
        if response.status_code == 204:
            errors.append("METAR AWC: tidak ada data tersedia untuk ICAO yang dipilih.")
        else:
            payload = response.json()
            records = _records_from_json(payload)
            if not records:
                errors.append("METAR AWC: respons valid tetapi tidak berisi record METAR.")
            for rec in records:
                icao = _record_icao(rec)
                if icao in result:
                    raw = _record_raw(rec, ("rawOb", "raw_text", "raw"))
                    if raw:
                        result[icao]["metar"] = raw
                        result[icao]["metar_source"] = "AviationWeather.gov"
    except Exception as exc:
        errors.append(f"METAR AWC: {exc}")

    # TAF
    try:
        response = _http_get(
            AWC_TAF_API,
            params={"ids": joined, "format": "json"},
        )
        if response.status_code == 204:
            errors.append("TAF AWC: tidak ada data tersedia untuk ICAO yang dipilih.")
        else:
            payload = response.json()
            records = _records_from_json(payload)
            if not records:
                errors.append("TAF AWC: respons valid tetapi tidak berisi record TAF.")
            for rec in records:
                icao = _record_icao(rec)
                if icao in result:
                    raw = _record_raw(rec, ("rawTAF", "raw_text", "raw"))
                    if raw:
                        result[icao]["taf"] = raw
                        result[icao]["taf_source"] = "AviationWeather.gov"
    except Exception as exc:
        errors.append(f"TAF AWC: {exc}")

    return result, errors


# ------------------------------------------------------------
# MAP SOURCES
# ------------------------------------------------------------
def _awc_wind_temp_url(level: int, forecast_hour: int) -> str:
    return f"{AWC_FAX_BASE}/F{forecast_hour:02d}_wind_{level:03d}_{WIND_TEMP_AREA}.gif"


def _next_sigwx_cycle(d: date, hour: int) -> tuple[date, int]:
    from datetime import timedelta

    cycles = [0, 6, 12, 18]
    hour = int(hour)
    available = [c for c in cycles if c <= hour]
    if available:
        return d, max(available)
    return d - timedelta(days=1), 18


def build_medium_sigwx_url(issue_date: date, issue_hour_utc: int) -> str:
    sig_date, cycle = _next_sigwx_cycle(issue_date, int(issue_hour_utc))
    ym = sig_date.strftime("%Y/%m")
    filename = f"sigwx_{sig_date:%Y%m%d}{cycle:02d}00"
    return BMKG_MEDIUM_SIGWX_TEMPLATE.format(ym=ym, filename=filename)


def _fetch_image(url: str) -> tuple[bytes | None, str | None]:
    try:
        response = _http_get(url)
        content = response.content
        ctype = response.headers.get("Content-Type", "")
        if "image" not in ctype and not content.startswith((b"\x89PNG", b"\xff\xd8", b"GIF8", b"RIFF")):
            return None, f"Sumber bukan image: {ctype or 'unknown'}"
        Image.open(io.BytesIO(content)).verify()
        return content, None
    except Exception as exc:
        return None, str(exc)


def fetch_products(issue_date: date, issue_hour_utc: int, wind_temp_fcst_hour: int = 6) -> tuple[list[dict], list[str]]:
    products: list[dict] = []
    errors: list[str] = []

    # 1. Satellite BMKG
    sat_bytes, sat_err = _fetch_image(BMKG_SATELLITE_URL)
    products.append(
        {
            "title": "CITRA SATELIT HIMAWARI — BMKG",
            "url": BMKG_SATELLITE_URL,
            "bytes": sat_bytes,
            "source": "BMKG",
        }
    )
    if sat_err:
        errors.append(f"Satelit BMKG: {sat_err}")

    # 2. Wind/Temp Area E Asia-Australia, FL050-FL390
    for level in WIND_TEMP_LEVELS:
        url = _awc_wind_temp_url(level, wind_temp_fcst_hour)
        img_bytes, err = _fetch_image(url)
        products.append(
            {
                "title": f"WIND/TEMP — AREA E ASIA-AUSTRALIA — FL{level:03d} (+{wind_temp_fcst_hour:02d}H)",
                "url": url,
                "bytes": img_bytes,
                "source": "AviationWeather.gov",
            }
        )
        if err:
            errors.append(f"Wind/Temp FL{level:03d}: {err}")

    # 3. Medium SIGWX
    medium_url = build_medium_sigwx_url(issue_date, issue_hour_utc)
    medium_bytes, medium_err = _fetch_image(medium_url)
    products.append(
        {
            "title": "MEDIUM LEVEL SIGWX — BMKG",
            "url": medium_url,
            "bytes": medium_bytes,
            "source": "BMKG",
        }
    )
    if medium_err:
        errors.append(f"Medium SIGWX BMKG: {medium_err}")

    # 4. High SIGWX
    high_bytes, high_err = _fetch_image(AWC_HIGH_SIGWX_URL)
    products.append(
        {
            "title": "HIGH LEVEL SIGWX — AREA E",
            "url": AWC_HIGH_SIGWX_URL,
            "bytes": high_bytes,
            "source": "AviationWeather.gov",
        }
    )
    if high_err:
        errors.append(f"High SIGWX: {high_err}")

    return products, errors


# ------------------------------------------------------------
# KOP SURAT
# ------------------------------------------------------------
def _load_kop_surat() -> bytes | None:
    base_dir = Path(__file__).resolve().parent
    for filename in KOP_SURAT_CANDIDATES:
        path = base_dir / filename
        if path.exists() and path.is_file():
            try:
                return path.read_bytes()
            except Exception:
                continue
    return None


# ------------------------------------------------------------
# PDF RENDERING
# ------------------------------------------------------------
def _draw_pdf_page(
    pdf,
    title: str,
    subtitle: str,
    body_lines: list[str],
    page_no: int,
    image_bytes: bytes | None = None,
    preview_collector: list[bytes] | None = None,
    kop_surat_bytes: bytes | None = None,
    orientation: str = "portrait",
):
    is_landscape = str(orientation).lower() == "landscape"
    page_size = (11.69, 8.27) if is_landscape else (8.27, 11.69)
    fig = plt.figure(figsize=page_size, facecolor="#ffffff")
    ax = fig.add_axes([0, 0, 1, 1])
    ax.axis("off")

    if kop_surat_bytes:
        try:
            kop_image = Image.open(io.BytesIO(kop_surat_bytes)).convert("RGB")
            kop_h = 0.105 if is_landscape else 0.065
            ax_kop = fig.add_axes([0.045, 0.865 if is_landscape else 0.915, 0.91, kop_h])
            ax_kop.imshow(kop_image, aspect="auto")
            ax_kop.axis("off")
        except Exception:
            kop_surat_bytes = None

    if not kop_surat_bytes:
        ax.add_patch(
            plt.Rectangle(
                (0.045, 0.865 if is_landscape else 0.915),
                0.91,
                0.065 if not is_landscape else 0.075,
                transform=ax.transAxes,
                facecolor="#eef6fb",
                edgecolor="#caddea",
                linewidth=0.9,
            )
        )

    title_y = 0.845 if is_landscape else (0.898 if kop_surat_bytes else 0.946)
    subtitle_y = 0.820 if is_landscape else (0.878 if kop_surat_bytes else 0.926)
    ax.text(
        0.065,
        title_y,
        title,
        transform=ax.transAxes,
        fontsize=12.5 if kop_surat_bytes else 15.5,
        fontweight="bold",
        color="#173653",
        va="center",
    )
    ax.text(
        0.065,
        subtitle_y,
        subtitle,
        transform=ax.transAxes,
        fontsize=7.2,
        color="#637c91",
        va="center",
    )

    if image_bytes:
        image = Image.open(io.BytesIO(image_bytes)).convert("RGB")
        if is_landscape:
            img_box = [0.045, 0.085, 0.91, 0.70]
        else:
            img_box = [0.055, 0.105, 0.89, 0.755]
        ax_img = fig.add_axes(img_box)
        ax_img.imshow(image, aspect="equal")
        ax_img.axis("off")
    else:
        y = 0.79 if is_landscape else (0.85 if kop_surat_bytes else 0.885)
        for line in body_lines:
            if not line:
                y -= 0.014
                continue
            if line.startswith("## "):
                ax.text(
                    0.065,
                    y,
                    line[3:],
                    transform=ax.transAxes,
                    fontsize=10.5,
                    fontweight="bold",
                    color="#176fa8",
                    va="top",
                )
                y -= 0.027
            elif line.startswith("### "):
                ax.text(
                    0.065,
                    y,
                    line[4:],
                    transform=ax.transAxes,
                    fontsize=9.2,
                    fontweight="bold",
                    color="#355d7b",
                    va="top",
                )
                y -= 0.023
            else:
                for wrapped in _wrap_text(line, 104 if not is_landscape else 142):
                    ax.text(
                        0.065,
                        y,
                        wrapped,
                        transform=ax.transAxes,
                        fontsize=8.1,
                        color="#263c50",
                        va="top",
                    )
                    y -= 0.018
            if y < 0.115:
                break

    ax.plot(
        [0.065, 0.935],
        [0.045, 0.045],
        transform=ax.transAxes,
        color="#d8e5ee",
        linewidth=0.8,
    )
    ax.text(
        0.065,
        0.025,
        "Stasiun Meteorologi Kelas I Djalaluddin Gorontalo",
        transform=ax.transAxes,
        fontsize=6.8,
        color="#6c8294",
        va="center",
    )
    ax.text(
        0.935,
        0.025,
        f"Page {page_no}",
        transform=ax.transAxes,
        fontsize=6.8,
        color="#6c8294",
        va="center",
        ha="right",
    )

    if preview_collector is not None:
        preview_buf = io.BytesIO()
        fig.savefig(
            preview_buf,
            format="png",
            dpi=85,
            bbox_inches="tight",
            facecolor="white",
        )
        preview_collector.append(preview_buf.getvalue())
        preview_buf.close()

    pdf.savefig(fig, bbox_inches="tight")
    plt.close(fig)


def _make_pdf(data: dict, return_previews: bool = False):
    out = io.BytesIO()
    previews: list[bytes] = []
    kop_surat_bytes = _load_kop_surat()

    with PdfPages(out) as pdf:
        page1 = [
            "## FLIGHT INFORMATION",
            f"Flight No        : {data['flight_no']}",
            f"Airline          : {data['airline']}",
            f"Depart At        : {data['depart_at']}",
            f"Issued At        : {data['issued_at']}",
            f"Aircraft / Type  : {data['aircraft']}",
            "",
            "## ROUTE AND ALTERNATE",
            f"Route            : {data['route']}",
            f"Alternate ({len(data.get('alternate_codes', []))}) : {data['alternate']}",
            "",
            "## AUTHORIZED BY",
            "Station          : Sta. Met. Kelas I Djalaluddin - Gorontalo",
            f"Shiftleader       : {data['shiftleader']}",
            f"Forecaster        : {data['forecaster']}",
            "",
            "## DISCLAIMER",
            "Dokumen ini merupakan flight document cadangan/kerja. METAR/TAF otomatis bersumber dari BMKG Satu dengan fallback AviationWeather.gov; seluruh data harus diverifikasi forecaster sebelum digunakan untuk pelayanan operasional.",
        ]
        _draw_pdf_page(
            pdf,
            "METEOROLOGICAL CONDITIONS",
            "FLIGHT DOCUMENT CADANGAN — METEOROLOGICAL CONDITIONS",
            page1,
            1,
            preview_collector=previews,
            kop_surat_bytes=kop_surat_bytes,
        )

        page2: list[str] = ["## AERODROME METAR AND TAF"]
        rows = data.get("aerodrome_rows", [])
        if rows:
            for item in rows:
                page2.extend(
                    [
                        "",
                        f"### {item.get('icao') or item.get('ident', '-') } — {item.get('name', '-')}",
                        f"METAR / SPECI : {item.get('metar') or '-'}",
                        f"TAF / TAFOR    : {item.get('taf') or '-'}",
                    ]
                )
        else:
            page2.extend(["Data METAR/TAF belum tersedia.", "Klik AMBIL/PERBARUI DATA untuk mengambil data otomatis."])

        _draw_pdf_page(
            pdf,
            "METEOROLOGICAL CONDITIONS",
            "FLIGHT DOCUMENT CADANGAN — METEOROLOGICAL CONDITIONS",
            page2,
            2,
            preview_collector=previews,
            kop_surat_bytes=kop_surat_bytes,
        )

        page_no = 3
        for product in data.get("products", []):
            if not product.get("bytes"):
                continue
            _draw_pdf_page(
                pdf,
                "METEOROLOGICAL CONDITIONS",
                product.get("title", "AVIATION WEATHER PRODUCT"),
                [],
                page_no,
                image_bytes=product["bytes"],
                preview_collector=previews,
                kop_surat_bytes=kop_surat_bytes,
                orientation="landscape",
            )
            page_no += 1

    pdf_bytes = out.getvalue()
    return (pdf_bytes, previews) if return_previews else pdf_bytes


def _docx_add_kop(header, kop_surat_bytes: bytes | None, width_in: float):
    if not kop_surat_bytes:
        return
    try:
        p = header.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run()
        run.add_picture(io.BytesIO(kop_surat_bytes), width=Inches(width_in))
    except Exception:
        pass


def _docx_add_image_fit(doc, image_bytes: bytes, max_width_in: float, max_height_in: float):
    image = Image.open(io.BytesIO(image_bytes))
    w, h = image.size
    if w <= 0 or h <= 0:
        return
    ratio = w / h
    width_in = max_width_in
    height_in = width_in / ratio
    if height_in > max_height_in:
        height_in = max_height_in
        width_in = height_in * ratio
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(io.BytesIO(image_bytes), width=Inches(width_in), height=Inches(height_in))


def _make_docx(data: dict) -> bytes:
    if not DOCX_AVAILABLE:
        raise RuntimeError("python-docx belum terpasang. Jalankan: pip install python-docx")

    doc = Document()
    section = doc.sections[0]
    section.header.is_linked_to_previous = False
    section.orientation = WD_ORIENT.PORTRAIT
    section.page_width = Inches(8.27)
    section.page_height = Inches(11.69)
    section.top_margin = Inches(0.55)
    section.bottom_margin = Inches(0.55)
    section.left_margin = Inches(0.65)
    section.right_margin = Inches(0.65)

    kop = _load_kop_surat()
    _docx_add_kop(section.header, kop, 6.6)

    normal = doc.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(9)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("METEOROLOGICAL CONDITIONS")
    r.bold = True
    r.font.size = Pt(18)
    r.font.name = "Arial"
    r.font.color.rgb = RGBColor(23, 54, 83)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("FLIGHT DOCUMENT CADANGAN")
    r.bold = True
    r.font.size = Pt(10)

    doc.add_heading("FLIGHT INFORMATION", level=1)
    t = doc.add_table(rows=0, cols=2)
    t.style = "Table Grid"
    flight_pairs = [
        ("Flight No", data.get("flight_no", "-")),
        ("Airline", data.get("airline", "-")),
        ("Depart At", data.get("depart_at", "-")),
        ("Issued At", data.get("issued_at", "-")),
        ("Aircraft / Type", data.get("aircraft", "-")),
        ("Route", data.get("route", "-")),
        ("Alternate", data.get("alternate", "-")),
    ]
    for k, v in flight_pairs:
        cells = t.add_row().cells
        cells[0].text = k
        cells[1].text = str(v)

    doc.add_heading("AUTHORIZED BY", level=1)
    for label, value in [
        ("Station", "Sta. Met. Kelas I Djalaluddin - Gorontalo"),
        ("Shiftleader", data.get("shiftleader", "-")),
        ("Forecaster", data.get("forecaster", "-")),
    ]:
        p = doc.add_paragraph()
        p.add_run(f"{label}: ").bold = True
        p.add_run(str(value))

    doc.add_page_break()
    doc.add_heading("AERODROME METAR AND TAF", level=1)
    for item in data.get("aerodrome_rows", []):
        p = doc.add_paragraph()
        r = p.add_run(f"{item.get('icao') or item.get('ident', '-') } — {item.get('name', '-')}")
        r.bold = True
        doc.add_paragraph(f"METAR / SPECI: {item.get('metar') or '-'}")
        doc.add_paragraph(f"TAF / TAFOR: {item.get('taf') or '-'}")

    products = [p for p in data.get("products", []) if p.get("bytes")]
    for product in products:
        section = doc.add_section(WD_SECTION.NEW_PAGE)
        section.header.is_linked_to_previous = False
        section.orientation = WD_ORIENT.LANDSCAPE
        section.page_width = Inches(11.69)
        section.page_height = Inches(8.27)
        section.top_margin = Inches(0.45)
        section.bottom_margin = Inches(0.45)
        section.left_margin = Inches(0.45)
        section.right_margin = Inches(0.45)
        _docx_add_kop(section.header, kop, 10.2)

        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run("METEOROLOGICAL CONDITIONS")
        r.bold = True
        r.font.size = Pt(12.5)
        r.font.name = "Arial"

        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(str(product.get("title", "AVIATION WEATHER PRODUCT")))
        r.bold = True
        r.font.size = Pt(9.5)

        _docx_add_image_fit(doc, product["bytes"], 10.4, 4.95)
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(f"Sumber: {product.get('source', '-')}")
        r.font.size = Pt(6.5)

    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()


def _build_preview_html(images: list[bytes], titles: list[str] | None = None) -> str:
    chunks = []
    titles = titles or []
    for idx, img in enumerate(images, start=1):
        encoded = base64.b64encode(img).decode("ascii")
        title = titles[idx - 1] if idx - 1 < len(titles) else f"Halaman {idx}"
        chunks.append(
            f"""
            <div style="margin:0 0 24px 0; padding:14px; border:1px solid #d8e5ee; border-radius:16px; background:#fff; box-shadow:0 4px 16px rgba(24,58,82,.08);">
                <div style="font-family:Arial,sans-serif;font-weight:700;color:#173653;font-size:14px;margin-bottom:8px;">{html.escape(title)} — Halaman {idx}</div>
                <img src="data:image/png;base64,{encoded}" style="display:block;width:100%;height:auto;border-radius:10px;">
            </div>
            """
        )
    body = "".join(chunks) if chunks else "<div style='font-family:Arial;padding:20px;'>Belum ada preview.</div>"
    return f"""
    <div style="height:900px; overflow-y:auto; padding:12px; background:#f4f8fb; border:1px solid #d8e5ee; border-radius:18px;">
        {body}
    </div>
    """


# ------------------------------------------------------------
# STREAMLIT UI
# ------------------------------------------------------------
def _select_or_manual(label: str, options: list[str], default_index: int, key_prefix: str) -> str:
    mode = st.radio(
        f"{label} Mode",
        ["Pilih dari daftar", "Manual"],
        horizontal=True,
        key=f"{key_prefix}_mode",
    )
    if mode == "Manual":
        return st.text_input(
            f"{label} Manual",
            key=f"{key_prefix}_manual",
            placeholder=f"Masukkan {label.lower()}...",
        ).strip()
    return st.selectbox(
        label,
        options,
        index=min(default_index, max(0, len(options) - 1)),
        key=f"{key_prefix}_select",
    )


def _airport_selector(label: str, airports: list[dict], default_idx: int, key_prefix: str, allow_multiple: bool = False):
    search = st.text_input(
        f"🔎 Cari {label}",
        placeholder="ICAO, IATA, nama bandara, atau kota...",
        key=f"{key_prefix}_search",
    )
    filtered = _filter_airports(airports, search)
    if not filtered:
        st.warning(f"Airport untuk pencarian '{search}' tidak ditemukan.")
        return [] if allow_multiple else None

    options = [_airport_label(a) for a in filtered]
    if allow_multiple:
        selected = st.multiselect(
            label,
            options,
            default=[],
            key=f"{key_prefix}_select",
            help="Pilih satu atau beberapa alternate. Anda juga dapat mencari berdasarkan ICAO/IATA/nama/kota.",
        )
        lookup = {opt: a for opt, a in zip(options, filtered)}
        return [lookup[x] for x in selected]

    idx = min(default_idx, len(options) - 1)
    selected = st.selectbox(label, options, index=idx, key=f"{key_prefix}_select")
    lookup = {opt: a for opt, a in zip(options, filtered)}
    return lookup[selected]


def render_flight_document_cadangan():
    st.markdown("## 📄 Flight Document Cadangan")
    st.caption(
        "Generator dokumen cadangan: METAR/TAF utama via BMKG Satu, fallback AviationWeather.gov, verifikasi manual, kop surat setiap halaman, dan preview PDF bergulir."
    )

    if "fdc_v4_result" not in st.session_state:
        st.session_state["fdc_v4_result"] = {}
    if "fdc_v4_last_errors" not in st.session_state:
        st.session_state["fdc_v4_last_errors"] = []

    airports, airport_warning = load_indonesia_airports()
    if airport_warning:
        st.info(f"ℹ️ {airport_warning}")

    forecaster_options = _get_forecaster_options()

    left, right = st.columns([1.0, 1.35], gap="large")

    with left:
        st.markdown("### ✈️ INFORMASI PENERBANGAN")
        st.caption("Daftar cepat sesuai data yang Anda berikan, tetapi tetap tersedia pilihan manual.")

        c1, c2 = st.columns(2)
        with c1:
            flight_no = _select_or_manual("Flight No", QUICK_FLIGHT_NOS, 1, "fdc_v4_flight")
        with c2:
            airline = _select_or_manual("Airline", QUICK_AIRLINES, 1, "fdc_v4_airline")

        c3, c4 = st.columns(2)
        with c3:
            aircraft = st.text_input(
                "Aircraft / Type",
                value="A320",
                key="fdc_v4_aircraft",
                placeholder="Contoh: A320",
            ).strip()
        with c4:
            depart_at = st.text_input(
                "Depart At (UTC)",
                value="06:50 UTC",
                key="fdc_v4_depart",
                placeholder="Contoh: 06:50 UTC",
            ).strip()

        c5, c6 = st.columns(2)
        with c5:
            issue_date = st.date_input("Issued Date (UTC)", value=date.today(), key="fdc_v4_issue_date")
        with c6:
            issue_time = st.time_input(
                "Issued Time (UTC)",
                value=datetime.now(timezone.utc).time().replace(second=0, microsecond=0),
                step=60,
                key="fdc_v4_issue_time",
            )

        st.markdown("### 🧭 ROUTE & ALTERNATE")
        dep_default = next((i for i, a in enumerate(airports) if a.get("icao") == "WAMG"), 0)
        dest_default = next((i for i, a in enumerate(airports) if a.get("icao") == "WAAA"), min(1, len(airports) - 1))

        departure = _airport_selector("Departure", airports, dep_default, "fdc_v4_departure")
        destination = _airport_selector("Destination", airports, dest_default, "fdc_v4_destination")
        alternate_airports = _airport_selector("Alternate Airports", airports, 0, "fdc_v4_alternate", allow_multiple=True)

        manual_route_mode = st.checkbox(
            "✏️ Tambahkan airport/ICAO manual untuk route/alternate",
            value=False,
            key="fdc_v4_manual_route_enable",
        )
        manual_route_text = ""
        if manual_route_mode:
            manual_route_text = st.text_input(
                "ICAO tambahan (pisahkan koma/spasi)",
                key="fdc_v4_manual_route",
                placeholder="Contoh: WARR, WIII, WADD",
            ).strip().upper()

        st.markdown("### 👥 AUTHORIZED BY")
        shiftleader = st.text_input(
            "Shiftleader On Duty",
            value="RONI RIDWAN BANDANI",
            key="fdc_v4_shiftleader",
        ).strip()

        fc_mode = st.radio(
            "Forecaster Mode",
            ["Pilih dari data", "Manual"],
            horizontal=True,
            key="fdc_v4_forecaster_mode",
        )
        if fc_mode == "Manual":
            forecaster = st.text_input(
                "Forecaster On Duty (Manual)",
                key="fdc_v4_forecaster_manual",
            ).strip()
        else:
            forecaster = st.selectbox(
                "Forecaster On Duty",
                forecaster_options,
                key="fdc_v4_forecaster_select",
            )

        st.markdown("### 🌬️ WIND / TEMP")
        wind_fcst_hour = st.selectbox(
            "Valid Forecast Wind/Temp",
            WIND_TEMP_FCST_HOURS,
            index=0,
            format_func=lambda x: f"+{x:02d} jam",
            key="fdc_v4_wind_fcst_hour",
            help="Area E = Asia-Australia pada sumber AviationWeather.gov.",
        )

        with st.expander("🔐 Akses BMKG Satu — METAR / TAF", expanded=False):
            st.caption("Kredensial hanya dipakai untuk sesi dashboard ini dan tidak ditulis ke file/database.")
            env_user = os.getenv("BMKGSATU_USERNAME", "")
            env_pass = os.getenv("BMKGSATU_PASSWORD", "")
            if "fdc_bmkg_satu_username" not in st.session_state:
                st.session_state["fdc_bmkg_satu_username"] = env_user
            if "fdc_bmkg_satu_password" not in st.session_state:
                st.session_state["fdc_bmkg_satu_password"] = env_pass
            st.text_input("Username BMKG Satu", key="fdc_bmkg_satu_username")
            st.text_input("Password BMKG Satu", type="password", key="fdc_bmkg_satu_password")
            if _bmkg_satu_token_valid():
                exp = _safe_str(st.session_state.get("fdc_bmkg_satu_exp"))
                st.success(f"✅ Token BMKG Satu aktif{f' sampai {exp}' if exp else ''}.")
            else:
                st.info("Belum login. Token akan diperoleh otomatis saat tombol pengambilan data ditekan.")

        st.markdown("### 🔄 DATA OTOMATIS")
        fetch = st.button(
            "🚀 AMBIL / PERBARUI DATA PENERBANGAN & METEOROLOGI",
            use_container_width=True,
            type="primary",
            key="fdc_v4_fetch_btn",
        )

        if fetch:
            selected_airports: list[dict] = []
            if departure:
                selected_airports.append(departure)
            if destination:
                selected_airports.append(destination)
            selected_airports.extend(alternate_airports)

            if manual_route_text:
                for token in re.split(r"[\s,;]+", manual_route_text):
                    token = token.strip().upper()
                    if re.fullmatch(r"[A-Z0-9]{4}", token):
                        existing = next((a for a in airports if a.get("icao") == token), None)
                        if existing:
                            selected_airports.append(existing)
                        else:
                            selected_airports.append(
                                {
                                    "ident": token,
                                    "icao": token,
                                    "iata": "",
                                    "name": f"Manual ICAO {token}",
                                    "municipality": "",
                                }
                            )

            unique_airports: list[dict] = []
            seen = set()
            for a in selected_airports:
                key = (a.get("icao") or a.get("ident") or "").upper()
                if key and key not in seen:
                    unique_airports.append(a)
                    seen.add(key)

            icaos = [a.get("icao", "") for a in unique_airports if re.fullmatch(r"[A-Z0-9]{4}", str(a.get("icao", "")).upper())]
            bmkg_user = st.session_state.get("fdc_bmkg_satu_username", "")
            bmkg_pass = st.session_state.get("fdc_bmkg_satu_password", "")
            bmkg_map, bmkg_errors = fetch_bmkg_satu_metar_taf(icaos, issue_date, bmkg_user, bmkg_pass)
            awc_map, awc_errors = fetch_awc_metar_taf(icaos)

            aero_rows = []
            for a in unique_airports:
                icao = _safe_str(a.get("icao")).upper()
                bm = bmkg_map.get(icao, {})
                aw = awc_map.get(icao, {})

                metar = bm.get("metar") or aw.get("metar") or ""
                taf = bm.get("taf") or aw.get("taf") or ""
                metar_source = "BMKG Satu" if bm.get("metar") else ("AviationWeather.gov" if aw.get("metar") else "Manual/Belum tersedia")
                taf_source = "BMKG Satu" if bm.get("taf") else ("AviationWeather.gov" if aw.get("taf") else "Manual/Belum tersedia")

                aero_rows.append(
                    {
                        "icao": icao or a.get("ident", "-"),
                        "name": a.get("name", a.get("ident", "-")),
                        "municipality": a.get("municipality", ""),
                        "metar": metar,
                        "metar_source": metar_source,
                        "taf": taf,
                        "taf_source": taf_source,
                    }
                )

            products, product_errors = fetch_products(issue_date, int(issue_time.hour), int(wind_fcst_hour))

            st.session_state["fdc_v4_result"] = {
                "aerodrome_rows": aero_rows,
                "products": products,
                "fetched_at": datetime.now(timezone.utc).strftime("%d %b %Y %H:%M UTC"),
                "flight_no": flight_no,
                "airline": airline,
                "shiftleader": shiftleader,
                "forecaster": forecaster,
            }
            st.session_state["fdc_v4_last_errors"] = bmkg_errors + awc_errors + product_errors
            st.session_state["fdc_v4_weather_source"] = "BMKG Satu → AviationWeather.gov → Manual"

        result = st.session_state["fdc_v4_result"]
        if result.get("aerodrome_rows"):
            st.markdown("### ✅ VERIFIKASI METAR / TAF")
            st.info("Urutan sumber otomatis: BMKG Satu → AviationWeather.gov → Manual. Setiap report tetap dapat diedit/diisi manual sebelum PDF dibuat.")
            st.caption(
                f"Data terakhir diperbarui: {result.get('fetched_at', '-')} — sumber: {st.session_state.get('fdc_v4_weather_source', 'BMKG Satu → AviationWeather.gov → Manual')}."
            )
            edited = st.data_editor(
                pd.DataFrame(result["aerodrome_rows"]),
                use_container_width=True,
                hide_index=True,
                num_rows="fixed",
                key="fdc_v4_weather_editor",
                column_config={
                    "icao": st.column_config.TextColumn("ICAO", disabled=True),
                    "name": st.column_config.TextColumn("Bandara", disabled=True),
                    "municipality": st.column_config.TextColumn("Kota", disabled=True),
                    "metar": st.column_config.TextColumn("METAR / SPECI", width="large"),
                    "metar_source": st.column_config.TextColumn("Sumber METAR", disabled=True, width="small"),
                    "taf": st.column_config.TextColumn("TAF / TAFOR", width="large"),
                    "taf_source": st.column_config.TextColumn("Sumber TAF", disabled=True, width="small"),
                },
            )
            result["aerodrome_rows"] = edited.to_dict("records")
            st.session_state["fdc_v4_result"] = result

        if st.session_state.get("fdc_v4_last_errors"):
            with st.expander("⚠️ Ada sumber yang gagal diambil", expanded=False):
                for err in st.session_state["fdc_v4_last_errors"]:
                    st.write(f"• {err}")

    departure_code = departure.get("icao") if departure else "-"
    destination_code = destination.get("icao") if destination else "-"
    departure_name = departure.get("name") if departure else "Departure"
    destination_name = destination.get("name") if destination else "Destination"

    route = f"{departure_code} — {departure_name}  →  {destination_code} — {destination_name}"
    alternate_codes = []
    alternate_full = []
    for a in alternate_airports:
        code = a.get("icao") or a.get("ident")
        if code:
            alternate_codes.append(str(code).upper())
            alternate_full.append(f"{str(code).upper()} — {a.get('name', '-')}")

    if manual_route_text:
        for token in re.split(r"[\s,;]+", manual_route_text):
            token = token.strip().upper()
            if re.fullmatch(r"[A-Z0-9]{4}", token) and token not in alternate_codes and token not in {departure_code, destination_code}:
                alternate_codes.append(token)
                alternate_full.append(token)

    alternate_text = "  ".join(alternate_codes) if alternate_codes else "-"

    payload = {
        "flight_no": flight_no or "-",
        "airline": airline or "-",
        "depart_at": depart_at or "-",
        "issued_at": f"{issue_date:%d %b %Y} {issue_time:%H:%M} UTC",
        "aircraft": aircraft or "-",
        "route": route,
        "alternate": alternate_text,
        "alternate_codes": alternate_codes,
        "shiftleader": shiftleader or "-",
        "forecaster": forecaster or "-",
        "aerodrome_rows": st.session_state["fdc_v4_result"].get("aerodrome_rows", []),
        "products": st.session_state["fdc_v4_result"].get("products", []),
    }

    pdf_bytes, preview_images = _make_pdf(payload, return_previews=True)

    with right:
        st.markdown("### 👁️ PREVIEW FLIGHT DOCUMENT")
        st.caption(
            "Preview ditampilkan sebagai lembar gambar yang dapat digulir; tidak menggunakan iframe PDF dan tidak membutuhkan PyMuPDF."
        )

        file_stub = re.sub(r"[^A-Za-z0-9_-]+", "_", flight_no or "FLIGHT")
        file_name = f"BMKG-FD-{issue_date:%y%m}-{file_stub}.pdf"
        st.download_button(
            "⬇️ DOWNLOAD FLIGHT DOCUMENT PDF",
            data=pdf_bytes,
            file_name=file_name,
            mime="application/pdf",
            use_container_width=True,
            key="fdc_v4_download",
        )

        if DOCX_AVAILABLE:
            try:
                docx_bytes = _make_docx(payload)
                word_name = f"BMKG-FD-{issue_date:%y%m}-{file_stub}.docx"
                st.download_button(
                    "📝 DOWNLOAD FLIGHT DOCUMENT WORD",
                    data=docx_bytes,
                    file_name=word_name,
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True,
                    key="fdc_v4_download_word",
                )
            except Exception as exc:
                st.warning(f"Word belum dapat dibuat: {exc}")
        else:
            st.info("📄 Menu Word membutuhkan library `python-docx`. Instal dengan `pip install python-docx`.")

        if preview_images:
            st.components.v1.html(
                _build_preview_html(preview_images),
                height=930,
                scrolling=False,
            )
        else:
            st.info("Preview belum tersedia.")

        st.markdown("### 🧾 KOP SURAT")
        if _load_kop_surat():
            st.success("Kop surat terdeteksi dan akan dipasang pada setiap halaman PDF.")
        else:
            st.info("Kop surat belum dipasang. Letakkan file `kop_surat.png` di folder modul ini untuk menampilkannya pada setiap halaman.")

        st.markdown("### 🌐 SUMBER PRODUK OTOMATIS")
        st.markdown(
            f"- **METAR/TAF:** BMKG Satu API → AviationWeather.gov Data API → Manual\n"
            f"- **Wind/Temp Area E Asia-Australia:** `{_awc_wind_temp_url(390, int(wind_fcst_hour))}`\n"
            f"- **Satelit:** `{BMKG_SATELLITE_URL}`\n"
            f"- **Medium SIGWX:** `{build_medium_sigwx_url(issue_date, int(issue_time.hour))}`\n"
            f"- **High SIGWX:** `{AWC_HIGH_SIGWX_URL}`"
        )


__all__ = ["render_flight_document_cadangan"]# pages/meteorologi_penerbangan/flight_document_cadangan.py
# ============================================================
# FLIGHT DOCUMENT CADANGAN - AUTO V4 BACKUP AWC
#
# Perubahan V4:
# - Flight No: pilihan daftar cepat ATAU manual.
# - Airline: pilihan daftar cepat ATAU manual.
# - Shiftleader: default RONI RIDWAN BANDANI, tetap editable.
# - Forecaster: dropdown dari data yang tersedia di .common bila ada,
#   dengan fallback nama yang sudah digunakan pada dokumen/dashboard.
# - Destination & Alternate: katalog airport Indonesia yang diambil
#   dari OurAirports (fallback manual bila katalog tidak tersedia).
# - METAR/TAF: sumber utama BMKG Satu API; fallback AviationWeather.gov Data API.
# - Bila AWC gagal/tidak memiliki data, baris METAR/TAF tetap tersedia untuk input/edit manual.
# - Status sumber METAR/TAF ditampilkan sebagai BMKG Satu / AWC / Manual.
# - Kredensial BMKG Satu tidak di-hardcode; dapat melalui field sesi atau environment.
# - Peta Wind/Temp Area E (Asia-Australia), FL050 s.d. FL390 otomatis.
# - Satelit BMKG H08 otomatis.
# - Medium SIGWX BMKG menggunakan tanggal/cycle dinamis pada URL.
# - High SIGWX memakai produk F24 yang diberikan pengguna.
# - Preview PDF tanpa PyMuPDF: semua halaman ditampilkan vertikal
# - Halaman produk peta (satelit, wind/temp, SIGWX) dibuat landscape.
# - Tersedia download Word (.docx), dengan halaman peta landscape.
#   dalam panel scroll, sehingga tidak perlu memilih nomor halaman.
# - Nama fungsi render_flight_document_cadangan() dipertahankan.
#
# Catatan operasional:
# - Daftar airline/flight number adalah daftar cepat sesuai daftar yang
#   diberikan pengguna; opsi manual selalu tersedia.
# - Katalog airport pihak ketiga hanya digunakan sebagai daftar pencarian.
#   Data cuaca operasional diambil dari AviationWeather.gov API.
# - Semua data otomatis tetap perlu diverifikasi forecaster sebelum
#   digunakan sebagai dokumen operasional.
# ============================================================

from __future__ import annotations

import base64
import html
import io
import os
import re
from datetime import date, datetime, timezone
from pathlib import Path

import matplotlib.pyplot as plt
from matplotlib.backends.backend_pdf import PdfPages
from PIL import Image
import pandas as pd
import requests
import streamlit as st

try:
    from docx import Document
    from docx.enum.section import WD_ORIENT, WD_SECTION
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Inches, Pt, RGBColor
    DOCX_AVAILABLE = True
except Exception:
    DOCX_AVAILABLE = False

try:
    from . import common as _common
except Exception:
    _common = None


# ------------------------------------------------------------
# SOURCES
# ------------------------------------------------------------
AWC_METAR_API = "https://aviationweather.gov/api/data/metar"
AWC_TAF_API = "https://aviationweather.gov/api/data/taf"
AWC_FAX_BASE = "https://aviationweather.gov/data/products/fax"
BMKG_SATELLITE_URL = "https://inderaja.bmkg.go.id/IMAGE/HIMA/H08_EH_Indonesia.png"
BMKG_MEDIUM_SIGWX_PAGE = "https://web-aviation.bmkg.go.id/web/sigwx_medium_level.php"
BMKG_SATU_LOGIN_URL = "https://bmkgsatu.bmkg.go.id/api/v21/user/session/login"
BMKG_SATU_GTS_URL = "https://bmkgsatu.bmkg.go.id/api/v21/gts/entry"
BMKG_SATU_TAF_TYPE_CANDIDATES = ("taf", "tafor", "aerodrome")

BMKG_MEDIUM_SIGWX_TEMPLATE = (
    "https://web-aviation.bmkg.go.id/model/mediumsigwx/{ym}/{filename}.jpeg?id=2527864"
)
AWC_HIGH_SIGWX_URL = "https://aviationweather.gov/data/products/fax/F24_sigwx_hi_e.gif"

REQUEST_TIMEOUT = 30
USER_AGENT = "BMKG-Gorontalo-Flight-Document/4.0"

# Kop surat resmi (opsional). Letakkan file PNG/JPG di folder modul dengan
# salah satu nama berikut. Jika belum ada, modul tetap berjalan tanpa kop.
KOP_SURAT_CANDIDATES = [
    "kop_surat.png",
    "kop_surat.jpg",
    "kop_surat.jpeg",
]

# Area E pada AWC adalah Asia-Australia.
# Pengguna meminta FL050 s.d. FL390.
WIND_TEMP_LEVELS = [50, 100, 180, 240, 300, 340, 390]
WIND_TEMP_FCST_HOURS = [6, 12, 18, 24, 30, 36]
WIND_TEMP_AREA = "e"

QUICK_AIRLINES = [
    "Garuda Indonesia",
    "Lion Air",
    "Batik Air",
    "Rimbun",
    "Wings Air",
    "Susi Air",
]
QUICK_FLIGHT_NOS = [
    "GA-645",
    "JT-793",
    "ID-6243",
]

# Fallback bila .common tidak menyediakan daftar forecaster.
FALLBACK_FORECASTERS = [
    "Virginia Rumimpunu",
    "Arimi Pratiwi Gani, S.Tr",
]

# Fallback minimal agar modul tetap bisa dipakai meskipun jaringan katalog gagal.
FALLBACK_AIRPORTS = [
    {"ident": "WAMG", "icao": "WAMG", "iata": "GTO", "name": "Djalaluddin Airport", "municipality": "Gorontalo"},
    {"ident": "WAAA", "icao": "WAAA", "iata": "UPG", "name": "Sultan Hasanuddin International Airport", "municipality": "Makassar"},
    {"ident": "WAMM", "icao": "WAMM", "iata": "MDC", "name": "Sam Ratulangi International Airport", "municipality": "Manado"},
    {"ident": "WAFW", "icao": "WAFW", "iata": "LUW", "name": "Luwuk Bubung Airport", "municipality": "Luwuk"},
    {"ident": "WAFF", "icao": "WAFF", "iata": "PLW", "name": "Mutiara SIS Al-Jufri Airport", "municipality": "Palu"},
    {"ident": "WALL", "icao": "WALL", "iata": "BPN", "name": "Sultan Aji Muhammad Sulaiman Sepinggan International Airport", "municipality": "Balikpapan"},
    {"ident": "WAWW", "icao": "WAWW", "iata": "KDI", "name": "Haluoleo Airport", "municipality": "Kendari"},
    {"ident": "WARR", "icao": "WARR", "iata": "SUB", "name": "Juanda International Airport", "municipality": "Surabaya"},
    {"ident": "WIII", "icao": "WIII", "iata": "CGK", "name": "Soekarno-Hatta International Airport", "municipality": "Jakarta"},
    {"ident": "WADD", "icao": "WADD", "iata": "DPS", "name": "I Gusti Ngurah Rai International Airport", "municipality": "Denpasar"},
    {"ident": "WADL", "icao": "WADL", "iata": "LOP", "name": "Lombok International Airport", "municipality": "Lombok"},
    {"ident": "WICC", "icao": "WICC", "iata": "BDO", "name": "Husein Sastranegara International Airport", "municipality": "Bandung"},
    {"ident": "WITT", "icao": "WITT", "iata": "BTJ", "name": "Sultan Iskandar Muda International Airport", "municipality": "Banda Aceh"},
    {"ident": "WIMM", "icao": "WIMM", "iata": "KNO", "name": "Kualanamu International Airport", "municipality": "Medan"},
    {"ident": "WIDD", "icao": "WIDD", "iata": "BTH", "name": "Hang Nadim International Airport", "municipality": "Batam"},
]


# ------------------------------------------------------------
# HTTP / TEXT HELPERS
# ------------------------------------------------------------
def _headers() -> dict[str, str]:
    return {
        "User-Agent": USER_AGENT,
        "Accept": "application/json,text/plain,image/avif,image/webp,image/apng,image/*,*/*;q=0.8",
    }


def _http_get(url: str, *, params: dict | None = None) -> requests.Response:
    response = requests.get(
        url,
        params=params,
        headers=_headers(),
        timeout=REQUEST_TIMEOUT,
    )
    response.raise_for_status()
    return response


def _safe_str(value) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    return "" if text.lower() in {"nan", "none"} else text


def _normalize_text(value: str) -> str:
    value = _safe_str(value).lower()
    value = re.sub(r"[^a-z0-9]+", " ", value)
    return re.sub(r"\s+", " ", value).strip()


def _wrap_text(text: str, width: int = 105) -> list[str]:
    text = str(text or "-")
    lines: list[str] = []
    for raw_line in text.splitlines() or ["-"]:
        words = raw_line.split()
        if not words:
            lines.append("")
            continue
        current = ""
        for word in words:
            candidate = f"{current} {word}".strip()
            if len(candidate) <= width:
                current = candidate
            else:
                if current:
                    lines.append(current)
                current = word
        if current:
            lines.append(current)
    return lines or ["-"]


def _unique(items: list[str]) -> list[str]:
    result: list[str] = []
    seen = set()
    for item in items:
        item = _safe_str(item)
        if item and item not in seen:
            result.append(item)
            seen.add(item)
    return result


# ------------------------------------------------------------
# FORECASTER LIST
# ------------------------------------------------------------
def _get_forecaster_options() -> list[str]:
    candidates = []
    if _common is not None:
        for attr in (
            "DAFTAR_FORECASTER",
            "FORECASTER_OPTIONS",
            "FORECASTER_LIST",
            "LIST_FORECASTER",
            "NAMA_FORECASTER",
        ):
            value = getattr(_common, attr, None)
            if isinstance(value, (list, tuple, set)):
                candidates.extend(str(x).strip() for x in value if str(x).strip())

    candidates.extend(FALLBACK_FORECASTERS)
    return _unique(candidates)


# ------------------------------------------------------------
# AIRPORT CATALOG - INDONESIA
# ------------------------------------------------------------
@st.cache_data(ttl=24 * 60 * 60, show_spinner=False)
def load_indonesia_airports() -> tuple[list[dict], str | None]:
    """Ambil daftar airport Indonesia dari OurAirports, diperbarui harian."""
    url = "https://ourairports.com/data/airports.csv"
    try:
        response = requests.get(url, headers=_headers(), timeout=REQUEST_TIMEOUT)
        response.raise_for_status()
        df = pd.read_csv(io.BytesIO(response.content), low_memory=False)
        if "iso_country" not in df.columns:
            raise ValueError("Kolom iso_country tidak ditemukan pada airports.csv")

        df = df[df["iso_country"].astype(str).str.upper().eq("ID")].copy()
        if "type" in df.columns:
            df = df[~df["type"].astype(str).str.lower().eq("closed_airport")]

        rows: list[dict] = []
        for _, r in df.iterrows():
            icao = _safe_str(r.get("icao_code")) or _safe_str(r.get("gps_code")) or _safe_str(r.get("ident"))
            ident = _safe_str(r.get("ident")) or icao
            if not ident:
                continue
            rows.append(
                {
                    "ident": ident,
                    "icao": icao,
                    "iata": _safe_str(r.get("iata_code")),
                    "name": _safe_str(r.get("name")) or ident,
                    "municipality": _safe_str(r.get("municipality")),
                    "type": _safe_str(r.get("type")),
                    "scheduled_service": _safe_str(r.get("scheduled_service")),
                }
            )

        if not rows:
            raise ValueError("Tidak ada airport Indonesia yang berhasil dimuat.")

        rows.sort(key=lambda x: (_normalize_text(x["name"]), x["icao"], x["iata"]))
        return rows, None
    except Exception as exc:
        return FALLBACK_AIRPORTS, f"Katalog airport Indonesia gagal dimuat; memakai daftar cadangan. Detail: {exc}"


def _airport_label(a: dict) -> str:
    codes = _unique([a.get("icao", ""), a.get("iata", "")])
    code_text = "/".join(codes) if codes else a.get("ident", "-")
    muni = f" — {a['municipality']}" if _safe_str(a.get("municipality")) else ""
    return f"{code_text} — {a.get('name', a.get('ident', '-'))}{muni}"


def _filter_airports(airports: list[dict], query: str) -> list[dict]:
    q = _normalize_text(query)
    if not q:
        return airports
    parts = q.split()

    def match(a: dict) -> bool:
        hay = _normalize_text(
            " ".join(
                [
                    a.get("ident", ""),
                    a.get("icao", ""),
                    a.get("iata", ""),
                    a.get("name", ""),
                    a.get("municipality", ""),
                ]
            )
        )
        return all(part in hay for part in parts)

    return [a for a in airports if match(a)]


def _airport_by_value(airports: list[dict], value: str) -> dict | None:
    for a in airports:
        if value in {a.get("ident"), a.get("icao"), a.get("iata")}:  # exact code
            return a
        if value == _airport_label(a):
            return a
    return None


# ------------------------------------------------------------
# BMKG SATU LOGIN + GTS METAR / TAF
# ------------------------------------------------------------
def _parse_expiry(value: str | None):
    if not value:
        return None
    try:
        return datetime.fromisoformat(str(value).replace("Z", "+00:00"))
    except Exception:
        return None


def _bmkg_satu_token_valid() -> bool:
    token = _safe_str(st.session_state.get("fdc_bmkg_satu_token"))
    if not token:
        return False
    exp = _parse_expiry(st.session_state.get("fdc_bmkg_satu_exp"))
    if exp is None:
        return True
    return datetime.now(timezone.utc) < exp - pd.Timedelta(seconds=60).to_pytimedelta()


def login_bmkg_satu(username: str, password: str) -> tuple[str | None, str | None, str | None]:
    """Login BMKG Satu dan mengambil token Bearer.

    Kredensial tidak disimpan ke file. Token hanya disimpan di session_state
    Streamlit selama sesi dashboard aktif.
    """
    username = _safe_str(username)
    password = _safe_str(password)
    if not username or not password:
        return None, None, "Username/password BMKG Satu belum diisi."

    if _bmkg_satu_token_valid():
        token = _safe_str(st.session_state.get("fdc_bmkg_satu_token"))
        return token, _safe_str(st.session_state.get("fdc_bmkg_satu_exp")) or None, None

    try:
        response = requests.post(
            BMKG_SATU_LOGIN_URL,
            json={"username": username, "password": password},
            headers={
                **_headers(),
                "Content-Type": "application/json",
                "Origin": "https://bmkgsatu.bmkg.go.id",
                "Referer": "https://bmkgsatu.bmkg.go.id/",
            },
            timeout=REQUEST_TIMEOUT,
        )
        response.raise_for_status()
        payload = response.json()
        data = payload.get("data") if isinstance(payload, dict) else None
        token = _safe_str(data.get("token")) if isinstance(data, dict) else ""
        exp = _safe_str(data.get("exp")) if isinstance(data, dict) else ""
        if not token:
            return None, None, "Login BMKG Satu berhasil tetapi token tidak ditemukan pada response."

        st.session_state["fdc_bmkg_satu_token"] = token
        st.session_state["fdc_bmkg_satu_exp"] = exp
        return token, exp or None, None
    except Exception as exc:
        return None, None, f"Login BMKG Satu gagal: {exc}"


def _extract_gts_raw(rec) -> str:
    """Ambil raw sandi dari record GTS meskipun nama field API berubah."""
    if isinstance(rec, dict):
        preferred = (
            "sandi", "message", "raw", "raw_message", "raw_text", "text",
            "content", "value", "body"
        )
        for key in preferred:
            value = _safe_str(rec.get(key))
            if value and ("METAR" in value.upper() or "SPECI" in value.upper() or "TAF" in value.upper()):
                return value
        for key in ("data", "record", "attributes", "message_data"):
            nested = rec.get(key)
            found = _extract_gts_raw(nested)
            if found:
                return found
    elif isinstance(rec, list):
        for item in rec:
            found = _extract_gts_raw(item)
            if found:
                return found
    elif isinstance(rec, str):
        upper = rec.upper()
        if "METAR" in upper or "SPECI" in upper or "TAF" in upper:
            return rec.strip()
    return ""


def _extract_gts_icao(rec, raw: str = "") -> str:
    raw = _safe_str(raw).upper()
    match = re.search(r"\b(?:METAR|SPECI)\s+([A-Z0-9]{4})\b", raw)
    if not match:
        match = re.search(r"\bTAF(?:\s+AMD|\s+COR)?\s+([A-Z0-9]{4})\b", raw)
    if match:
        return match.group(1)

    if isinstance(rec, dict):
        for key in ("cccc", "icao", "icao_code", "icao_id", "station_icao", "stationId", "airport"):
            value = _safe_str(rec.get(key)).upper()
            if re.fullmatch(r"[A-Z0-9]{4}", value):
                return value
        for key in ("station", "data", "record", "attributes"):
            nested = rec.get(key)
            found = _extract_gts_icao(nested, raw)
            if found:
                return found
    return ""


def _extract_gts_timestamp(rec):
    if not isinstance(rec, dict):
        return None
    for key in (
        "data_timestamp", "timestamp", "dataTime", "datetime", "date_time",
        "received_timestamp", "received_at", "created_at", "updated_at",
    ):
        value = _safe_str(rec.get(key))
        parsed = _parse_expiry(value)
        if parsed:
            return parsed
    for key in ("data", "record", "attributes"):
        nested = rec.get(key)
        parsed = _extract_gts_timestamp(nested) if isinstance(nested, dict) else None
        if parsed:
            return parsed
    return None


def _gts_data_records(payload) -> list[dict]:
    if isinstance(payload, dict):
        data = payload.get("data")
        if isinstance(data, list):
            return [x for x in data if isinstance(x, dict)]
        if isinstance(data, dict):
            for key in ("data", "records", "items", "results"):
                items = data.get(key)
                if isinstance(items, list):
                    return [x for x in items if isinstance(x, dict)]
            return [data]
        for key in ("records", "items", "results"):
            items = payload.get(key)
            if isinstance(items, list):
                return [x for x in items if isinstance(x, dict)]
    elif isinstance(payload, list):
        return [x for x in payload if isinstance(x, dict)]
    return []


def _fetch_bmkg_satu_type(
    token: str,
    type_message: str,
    issue_date: date,
    target_icaos: set[str],
) -> tuple[dict[str, str], list[str]]:
    start = 0
    size = 100
    latest: dict[str, tuple[datetime | None, str]] = {}
    errors: list[str] = []
    date_from = f"{issue_date:%Y-%m-%d}T00:00:00Z"
    date_to = f"{issue_date:%Y-%m-%d}T23:59:59Z"

    for _page in range(20):
        params = {
            "start": start,
            "size": size,
            "type_message": type_message,
            "date_from": date_from,
            "date_to": date_to,
            "order_by": "data_timestamp",
            "is_order_by_asc": "false",
        }
        try:
            response = requests.get(
                BMKG_SATU_GTS_URL,
                params=params,
                headers={
                    **_headers(),
                    "Authorization": f"Bearer {token}",
                    "Origin": "https://bmkgsatu.bmkg.go.id",
                    "Referer": "https://bmkgsatu.bmkg.go.id/extractgts",
                },
                timeout=REQUEST_TIMEOUT,
            )
            if response.status_code == 204:
                break
            response.raise_for_status()
            payload = response.json()
            records = _gts_data_records(payload)
            if not records:
                break

            for rec in records:
                raw = _extract_gts_raw(rec)
                if not raw:
                    continue
                icao = _extract_gts_icao(rec, raw)
                if icao not in target_icaos:
                    continue
                ts = _extract_gts_timestamp(rec)
                current = latest.get(icao)
                if current is None or (ts is not None and (current[0] is None or ts > current[0])):
                    latest[icao] = (ts, raw)

            if target_icaos and target_icaos.issubset(latest.keys()):
                break
            if len(records) < size:
                break
            start += size
        except Exception as exc:
            errors.append(f"BMKG Satu {type_message.upper()}: {exc}")
            break

    return {icao: raw for icao, (_ts, raw) in latest.items()}, errors


def fetch_bmkg_satu_metar_taf(
    icaos: list[str],
    issue_date: date,
    username: str,
    password: str,
) -> tuple[dict[str, dict], list[str]]:
    """BMKG Satu menjadi sumber utama METAR/TAF."""
    clean_ids = {
        str(x).upper().strip()
        for x in icaos
        if re.fullmatch(r"[A-Z0-9]{4}", str(x).upper().strip())
    }
    result = {
        icao: {
            "icao": icao,
            "metar": "",
            "taf": "",
            "metar_source": "BMKG Satu",
            "taf_source": "BMKG Satu",
        }
        for icao in clean_ids
    }
    errors: list[str] = []
    if not clean_ids:
        return result, errors

    token, _exp, login_err = login_bmkg_satu(username, password)
    if login_err:
        return result, [login_err]

    metar_map, metar_errors = _fetch_bmkg_satu_type(token, "metar", issue_date, clean_ids)
    errors.extend(metar_errors)
    for icao, raw in metar_map.items():
        result[icao]["metar"] = raw

    taf_map: dict[str, str] = {}
    taf_found = False
    for taf_type in BMKG_SATU_TAF_TYPE_CANDIDATES:
        candidate, taf_errors = _fetch_bmkg_satu_type(token, taf_type, issue_date, clean_ids)
        if taf_errors and not taf_map:
            errors.extend(taf_errors)
        if candidate:
            taf_map = candidate
            taf_found = True
            break
    if not taf_found:
        errors.append("BMKG Satu TAF: data TAF tidak ditemukan dari type_message yang dicoba (taf/tafor/aerodrome).")
    for icao, raw in taf_map.items():
        result[icao]["taf"] = raw

    return result, errors


# ------------------------------------------------------------
# AWC METAR / TAF API
# ------------------------------------------------------------
def _records_from_json(payload) -> list[dict]:
    if isinstance(payload, dict):
        for key in ("data", "results", "records"):
            if isinstance(payload.get(key), list):
                return payload[key]
        # Some responses can return a single object.
        if any(k in payload for k in ("icaoId", "rawOb", "rawTAF", "station")):
            return [payload]
    if isinstance(payload, list):
        return payload
    return []


def _record_icao(rec: dict) -> str:
    station = rec.get("station") if isinstance(rec.get("station"), dict) else {}
    return (
        _safe_str(rec.get("icaoId"))
        or _safe_str(rec.get("stationId"))
        or _safe_str(rec.get("icao"))
        or _safe_str(station.get("icaoId"))
    ).upper()


def _record_raw(rec: dict, keys: tuple[str, ...]) -> str:
    for key in keys:
        value = _safe_str(rec.get(key))
        if value:
            return value
    return ""


def fetch_awc_metar_taf(icaos: list[str]) -> tuple[dict[str, dict], list[str]]:
    """Ambil METAR dan TAF terbaru dari AviationWeather.gov Data API.

    Tidak menggunakan Web Aviation BMKG untuk METAR/TAF.
    Jika AWC mengembalikan 204/tidak ada data, nilai dikosongkan agar
    operator dapat mengisi secara manual melalui editor.
    """
    clean_ids = _unique(
        [
            str(x).upper().strip()
            for x in icaos
            if re.fullmatch(r"[A-Z0-9]{4}", str(x).upper().strip())
        ]
    )
    if not clean_ids:
        return {}, []

    result = {
        icao: {
            "icao": icao,
            "metar": "",
            "taf": "",
            "metar_source": "Belum tersedia",
            "taf_source": "Belum tersedia",
        }
        for icao in clean_ids
    }
    errors: list[str] = []
    joined = ",".join(clean_ids)

    # -------------------------
    # METAR
    # -------------------------
    try:
        response = _http_get(
            AWC_METAR_API,
            params={"ids": joined, "format": "json"},
        )
        if response.status_code == 204:
            errors.append("METAR AWC: tidak ada data tersedia untuk ICAO yang dipilih.")
        else:
            payload = response.json()
            records = _records_from_json(payload)
            if not records:
                errors.append("METAR AWC: respons valid tetapi tidak berisi record METAR.")
            for rec in records:
                icao = _record_icao(rec)
                if icao in result:
                    raw = _record_raw(rec, ("rawOb", "raw_text", "raw"))
                    if raw:
                        result[icao]["metar"] = raw
                        result[icao]["metar_source"] = "AviationWeather.gov"
    except Exception as exc:
        errors.append(f"METAR AWC: {exc}")

    # -------------------------
    # TAF
    # -------------------------
    try:
        response = _http_get(
            AWC_TAF_API,
            params={"ids": joined, "format": "json"},
        )
        if response.status_code == 204:
            errors.append("TAF AWC: tidak ada data tersedia untuk ICAO yang dipilih.")
        else:
            payload = response.json()
            records = _records_from_json(payload)
            if not records:
                errors.append("TAF AWC: respons valid tetapi tidak berisi record TAF.")
            for rec in records:
                icao = _record_icao(rec)
                if icao in result:
                    raw = _record_raw(rec, ("rawTAF", "raw_text", "raw"))
                    if raw:
                        result[icao]["taf"] = raw
                        result[icao]["taf_source"] = "AviationWeather.gov"
    except Exception as exc:
        errors.append(f"TAF AWC: {exc}")

    # Tidak menganggap blank sebagai error fatal per bandara: operator masih
    # dapat mengisi kolom secara manual.
    return result, errors


# ------------------------------------------------------------
# MAP SOURCES
# ------------------------------------------------------------
def _awc_wind_temp_url(level: int, forecast_hour: int) -> str:
    return f"{AWC_FAX_BASE}/F{forecast_hour:02d}_wind_{level:03d}_{WIND_TEMP_AREA}.gif"


def _next_sigwx_cycle(d: date, hour: int) -> tuple[date, int]:
    """Pilih cycle synoptic yang paling baru sudah terbit: 00/06/12/18 UTC.

    Nama fungsi dipertahankan untuk kompatibilitas internal, tetapi perilakunya
    sengaja memakai cycle TERAKHIR yang tidak melewati waktu issue.
    Contoh 14 UTC -> 12 UTC; 02 UTC -> 18 UTC hari sebelumnya.
    """
    from datetime import timedelta

    cycles = [0, 6, 12, 18]
    hour = int(hour)
    available = [c for c in cycles if c <= hour]
    if available:
        return d, max(available)
    return d - timedelta(days=1), 18


def build_medium_sigwx_url(issue_date: date, issue_hour_utc: int) -> str:
    sig_date, cycle = _next_sigwx_cycle(issue_date, int(issue_hour_utc))
    ym = sig_date.strftime("%Y/%m")
    filename = f"sigwx_{sig_date:%Y%m%d}{cycle:02d}00"
    return BMKG_MEDIUM_SIGWX_TEMPLATE.format(ym=ym, filename=filename)


def _fetch_image(url: str) -> tuple[bytes | None, str | None]:
    try:
        response = _http_get(url)
        content = response.content
        ctype = response.headers.get("Content-Type", "")
        if "image" not in ctype and not content.startswith((b"\x89PNG", b"\xff\xd8", b"GIF8", b"RIFF")):
            return None, f"Sumber bukan image: {ctype or 'unknown'}"
        Image.open(io.BytesIO(content)).verify()
        return content, None
    except Exception as exc:
        return None, str(exc)


def fetch_products(issue_date: date, issue_hour_utc: int, wind_temp_fcst_hour: int = 6) -> tuple[list[dict], list[str]]:
    """Unduh semua produk peta yang diminta pengguna."""
    products: list[dict] = []
    errors: list[str] = []

    # 1. Satellite BMKG
    sat_bytes, sat_err = _fetch_image(BMKG_SATELLITE_URL)
    products.append(
        {
            "title": "CITRA SATELIT HIMAWARI — BMKG",
            "url": BMKG_SATELLITE_URL,
            "bytes": sat_bytes,
            "source": "BMKG",
        }
    )
    if sat_err:
        errors.append(f"Satelit BMKG: {sat_err}")

    # 2. Wind/Temp Area E Asia-Australia, FL050-FL390
    for level in WIND_TEMP_LEVELS:
        url = _awc_wind_temp_url(level, wind_temp_fcst_hour)
        img_bytes, err = _fetch_image(url)
        products.append(
            {
                "title": f"WIND/TEMP — AREA E ASIA-AUSTRALIA — FL{level:03d} (+{wind_temp_fcst_hour:02d}H)",
                "url": url,
                "bytes": img_bytes,
                "source": "AviationWeather.gov",
            }
        )
        if err:
            errors.append(f"Wind/Temp FL{level:03d}: {err}")

    # 3. Medium SIGWX — URL dinamis terhadap issue date/cycle.
    medium_url = build_medium_sigwx_url(issue_date, issue_hour_utc)
    medium_bytes, medium_err = _fetch_image(medium_url)
    products.append(
        {
            "title": "MEDIUM LEVEL SIGWX — BMKG",
            "url": medium_url,
            "bytes": medium_bytes,
            "source": "BMKG",
        }
    )
    if medium_err:
        errors.append(f"Medium SIGWX BMKG: {medium_err}")

    # 4. High SIGWX — URL yang diberikan pengguna.
    high_bytes, high_err = _fetch_image(AWC_HIGH_SIGWX_URL)
    products.append(
        {
            "title": "HIGH LEVEL SIGWX — AREA E",
            "url": AWC_HIGH_SIGWX_URL,
            "bytes": high_bytes,
            "source": "AviationWeather.gov",
        }
    )
    if high_err:
        errors.append(f"High SIGWX: {high_err}")

    return products, errors


# ------------------------------------------------------------
# KOP SURAT
# ------------------------------------------------------------
def _load_kop_surat() -> bytes | None:
    """Muat kop surat dari file lokal tanpa mewajibkan file tersebut ada."""
    base_dir = Path(__file__).resolve().parent
    for filename in KOP_SURAT_CANDIDATES:
        path = base_dir / filename
        if path.exists() and path.is_file():
            try:
                return path.read_bytes()
            except Exception:
                continue
    return None


# ------------------------------------------------------------
# PDF RENDERING
# ------------------------------------------------------------
def _draw_pdf_page(
    pdf,
    title: str,
    subtitle: str,
    body_lines: list[str],
    page_no: int,
    image_bytes: bytes | None = None,
    preview_collector: list[bytes] | None = None,
    kop_surat_bytes: bytes | None = None,
    orientation: str = "portrait",
):
    """Gambar satu halaman PDF. Halaman produk peta dapat landscape."""
    is_landscape = str(orientation).lower() == "landscape"
    page_size = (11.69, 8.27) if is_landscape else (8.27, 11.69)
    fig = plt.figure(figsize=page_size, facecolor="#ffffff")
    ax = fig.add_axes([0, 0, 1, 1])
    ax.axis("off")

    # Kop surat / header resmi
    if kop_surat_bytes:
        try:
            kop_image = Image.open(io.BytesIO(kop_surat_bytes)).convert("RGB")
            kop_h = 0.105 if is_landscape else 0.065
            ax_kop = fig.add_axes([0.045, 0.865 if is_landscape else 0.915, 0.91, kop_h])
            ax_kop.imshow(kop_image, aspect="auto")
            ax_kop.axis("off")
        except Exception:
            kop_surat_bytes = None

    if not kop_surat_bytes:
        ax.add_patch(
            plt.Rectangle(
                (0.045, 0.865 if is_landscape else 0.915),
                0.91,
                0.065 if not is_landscape else 0.075,
                transform=ax.transAxes,
                facecolor="#eef6fb",
                edgecolor="#caddea",
                linewidth=0.9,
            )
        )

    title_y = 0.845 if is_landscape else (0.898 if kop_surat_bytes else 0.946)
    subtitle_y = 0.820 if is_landscape else (0.878 if kop_surat_bytes else 0.926)
    ax.text(
        0.065,
        title_y,
        title,
        transform=ax.transAxes,
        fontsize=12.5 if kop_surat_bytes else 15.5,
        fontweight="bold",
        color="#173653",
        va="center",
    )
    ax.text(
        0.065,
        subtitle_y,
        subtitle,
        transform=ax.transAxes,
        fontsize=7.2,
        color="#637c91",
        va="center",
    )

    # Body atau image
    if image_bytes:
        image = Image.open(io.BytesIO(image_bytes)).convert("RGB")
        # Peta menempati area utama dan tetap landscape bila diminta.
        if is_landscape:
            img_box = [0.045, 0.085, 0.91, 0.70]
        else:
            img_box = [0.055, 0.105, 0.89, 0.755]
        ax_img = fig.add_axes(img_box)
        ax_img.imshow(image, aspect="equal")
        ax_img.axis("off")
    else:
        y = 0.79 if is_landscape else (0.85 if kop_surat_bytes else 0.885)
        for line in body_lines:
            if not line:
                y -= 0.014
                continue
            if line.startswith("## "):
                ax.text(
                    0.065,
                    y,
                    line[3:],
                    transform=ax.transAxes,
                    fontsize=10.5,
                    fontweight="bold",
                    color="#176fa8",
                    va="top",
                )
                y -= 0.027
            elif line.startswith("### "):
                ax.text(
                    0.065,
                    y,
                    line[4:],
                    transform=ax.transAxes,
                    fontsize=9.2,
                    fontweight="bold",
                    color="#355d7b",
                    va="top",
                )
                y -= 0.023
            else:
                for wrapped in _wrap_text(line, 104 if not is_landscape else 142):
                    ax.text(
                        0.065,
                        y,
                        wrapped,
                        transform=ax.transAxes,
                        fontsize=8.1,
                        color="#263c50",
                        va="top",
                    )
                    y -= 0.018
            if y < 0.115:
                break

    # Footer
    ax.plot(
        [0.065, 0.935],
        [0.045, 0.045],
        transform=ax.transAxes,
        color="#d8e5ee",
        linewidth=0.8,
    )
    ax.text(
        0.065,
        0.025,
        "Stasiun Meteorologi Kelas I Djalaluddin Gorontalo",
        transform=ax.transAxes,
        fontsize=6.8,
        color="#6c8294",
        va="center",
    )
    ax.text(
        0.935,
        0.025,
        f"Page {page_no}",
        transform=ax.transAxes,
        fontsize=6.8,
        color="#6c8294",
        va="center",
        ha="right",
    )

    if preview_collector is not None:
        preview_buf = io.BytesIO()
        fig.savefig(
            preview_buf,
            format="png",
            dpi=85,
            bbox_inches="tight",
            facecolor="white",
        )
        preview_collector.append(preview_buf.getvalue())
        preview_buf.close()

    pdf.savefig(fig, bbox_inches="tight")
    plt.close(fig)


def _make_pdf(data: dict, return_previews: bool = False):
    out = io.BytesIO()
    previews: list[bytes] = []
    kop_surat_bytes = _load_kop_surat()

    with PdfPages(out) as pdf:
        # PAGE 1
        page1 = [
            "## FLIGHT INFORMATION",
            f"Flight No        : {data['flight_no']}",
            f"Airline          : {data['airline']}",
            f"Depart At        : {data['depart_at']}",
            f"Issued At        : {data['issued_at']}",
            f"Aircraft / Type  : {data['aircraft']}",
            "",
            "## ROUTE AND ALTERNATE",
            f"Route            : {data['route']}",
            f"Alternate ({len(data.get('alternate_codes', []))}) : {data['alternate']}",
            "",
            "## AUTHORIZED BY",
            "Station          : Sta. Met. Kelas I Djalaluddin - Gorontalo",
            f"Shiftleader       : {data['shiftleader']}",
            f"Forecaster        : {data['forecaster']}",
            "",
            "## DISCLAIMER",
            "Dokumen ini merupakan flight document cadangan/kerja. METAR/TAF otomatis bersumber dari BMKG Satu dengan fallback AviationWeather.gov; seluruh data harus diverifikasi forecaster sebelum digunakan untuk pelayanan operasional.",
        ]
        _draw_pdf_page(
            pdf,
            "METEOROLOGICAL CONDITIONS",
            "FLIGHT DOCUMENT CADANGAN — METEOROLOGICAL CONDITIONS",
            page1,
            1,
            preview_collector=previews,
            kop_surat_bytes=kop_surat_bytes,
        )

        # PAGE 2 - METAR/TAF
        page2: list[str] = ["## AERODROME METAR AND TAF"]
        rows = data.get("aerodrome_rows", [])
        if rows:
            for item in rows:
                page2.extend(
                    [
                        "",
                        f"### {item.get('icao') or item.get('ident', '-') } — {item.get('name', '-')}",
                        f"METAR / SPECI : {item.get('metar') or '-'}",
                        f"TAF / TAFOR    : {item.get('taf') or '-'}",
                    ]
                )
        else:
            page2.extend(["Data METAR/TAF belum tersedia.", "Klik AMBIL/PERBARUI DATA untuk mengambil data otomatis."])

        _draw_pdf_page(
            pdf,
            "METEOROLOGICAL CONDITIONS",
            "FLIGHT DOCUMENT CADANGAN — METEOROLOGICAL CONDITIONS",
            page2,
            2,
            preview_collector=previews,
            kop_surat_bytes=kop_surat_bytes,
        )

        # PAGE 3+ PRODUCTS
        page_no = 3
        for product in data.get("products", []):
            if not product.get("bytes"):
                continue
            _draw_pdf_page(
                pdf,
                "METEOROLOGICAL CONDITIONS",
                product.get("title", "AVIATION WEATHER PRODUCT"),
                [],
                page_no,
                image_bytes=product["bytes"],
                preview_collector=previews,
                kop_surat_bytes=kop_surat_bytes,
                orientation="landscape",
            )
            page_no += 1

    pdf_bytes = out.getvalue()
    return (pdf_bytes, previews) if return_previews else pdf_bytes


def _docx_add_kop(header, kop_surat_bytes: bytes | None, width_in: float):
    if not kop_surat_bytes:
        return
    try:
        p = header.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run()
        run.add_picture(io.BytesIO(kop_surat_bytes), width=Inches(width_in))
    except Exception:
        pass


def _docx_add_image_fit(doc, image_bytes: bytes, max_width_in: float, max_height_in: float):
    """Tambahkan image ke Word dengan ukuran maksimum tanpa distorsi."""
    image = Image.open(io.BytesIO(image_bytes))
    w, h = image.size
    if w <= 0 or h <= 0:
        return
    ratio = w / h
    width_in = max_width_in
    height_in = width_in / ratio
    if height_in > max_height_in:
        height_in = max_height_in
        width_in = height_in * ratio
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(io.BytesIO(image_bytes), width=Inches(width_in), height=Inches(height_in))


def _make_docx(data: dict) -> bytes:
    """Buat versi Word dari flight document, termasuk halaman peta landscape."""
    if not DOCX_AVAILABLE:
        raise RuntimeError("python-docx belum terpasang. Jalankan: pip install python-docx")

    doc = Document()
    section = doc.sections[0]
    section.header.is_linked_to_previous = False
    section.orientation = WD_ORIENT.PORTRAIT
    section.page_width = Inches(8.27)
    section.page_height = Inches(11.69)
    section.top_margin = Inches(0.55)
    section.bottom_margin = Inches(0.55)
    section.left_margin = Inches(0.65)
    section.right_margin = Inches(0.65)

    kop = _load_kop_surat()
    _docx_add_kop(section.header, kop, 6.6)

    # Gaya dasar.
    normal = doc.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(9)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("METEOROLOGICAL CONDITIONS")
    r.bold = True
    r.font.size = Pt(18)
    r.font.name = "Arial"
    r.font.color.rgb = RGBColor(23, 54, 83)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("FLIGHT DOCUMENT CADANGAN")
    r.bold = True
    r.font.size = Pt(10)

    doc.add_heading("FLIGHT INFORMATION", level=1)
    t = doc.add_table(rows=0, cols=2)
    t.style = "Table Grid"
    flight_pairs = [
        ("Flight No", data.get("flight_no", "-")),
        ("Airline", data.get("airline", "-")),
        ("Depart At", data.get("depart_at", "-")),
        ("Issued At", data.get("issued_at", "-")),
        ("Aircraft / Type", data.get("aircraft", "-")),
        ("Route", data.get("route", "-")),
        ("Alternate", data.get("alternate", "-")),
    ]
    for k, v in flight_pairs:
        cells = t.add_row().cells
        cells[0].text = k
        cells[1].text = str(v)

    doc.add_heading("AUTHORIZED BY", level=1)
    for label, value in [
        ("Station", "Sta. Met. Kelas I Djalaluddin - Gorontalo"),
        ("Shiftleader", data.get("shiftleader", "-")),
        ("Forecaster", data.get("forecaster", "-")),
    ]:
        p = doc.add_paragraph()
        p.add_run(f"{label}: ").bold = True
        p.add_run(str(value))

    doc.add_page_break()
    doc.add_heading("AERODROME METAR AND TAF", level=1)
    for item in data.get("aerodrome_rows", []):
        p = doc.add_paragraph()
        r = p.add_run(f"{item.get('icao') or item.get('ident', '-') } — {item.get('name', '-')}")
        r.bold = True
        doc.add_paragraph(f"METAR / SPECI: {item.get('metar') or '-'}")
        doc.add_paragraph(f"TAF / TAFOR: {item.get('taf') or '-'}")

    products = [p for p in data.get("products", []) if p.get("bytes")]
    for product in products:
        section = doc.add_section(WD_SECTION.NEW_PAGE)
        section.header.is_linked_to_previous = False
        section.orientation = WD_ORIENT.LANDSCAPE
        section.page_width = Inches(11.69)
        section.page_height = Inches(8.27)
        section.top_margin = Inches(0.45)
        section.bottom_margin = Inches(0.45)
        section.left_margin = Inches(0.45)
        section.right_margin = Inches(0.45)
        _docx_add_kop(section.header, kop, 10.2)

        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run("METEOROLOGICAL CONDITIONS")
        r.bold = True
        r.font.size = Pt(12.5)
        r.font.name = "Arial"

        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(str(product.get("title", "AVIATION WEATHER PRODUCT")))
        r.bold = True
        r.font.size = Pt(9.5)

        _docx_add_image_fit(doc, product["bytes"], 10.4, 4.95)
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(f"Sumber: {product.get('source', '-')}" )
        r.font.size = Pt(6.5)

    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()


def _build_preview_html(images: list[bytes], titles: list[str] | None = None) -> str:
    chunks = []
    titles = titles or []
    for idx, img in enumerate(images, start=1):
        encoded = base64.b64encode(img).decode("ascii")
        title = titles[idx - 1] if idx - 1 < len(titles) else f"Halaman {idx}"
        chunks.append(
            f"""
            <div style=\"margin:0 0 24px 0; padding:14px; border:1px solid #d8e5ee; border-radius:16px; background:#fff; box-shadow:0 4px 16px rgba(24,58,82,.08);\">
                <div style=\"font-family:Arial,sans-serif;font-weight:700;color:#173653;font-size:14px;margin-bottom:8px;\">{html.escape(title)} — Halaman {idx}</div>
                <img src=\"data:image/png;base64,{encoded}\" style=\"display:block;width:100%;height:auto;border-radius:10px;\">
            </div>
            """
        )
    body = "".join(chunks) if chunks else "<div style='font-family:Arial;padding:20px;'>Belum ada preview.</div>"
    return f"""
    <div style=\"height:900px; overflow-y:auto; padding:12px; background:#f4f8fb; border:1px solid #d8e5ee; border-radius:18px;\">
        {body}
    </div>
    """


# ------------------------------------------------------------
# STREAMLIT UI
# ------------------------------------------------------------
def _select_or_manual(label: str, options: list[str], default_index: int, key_prefix: str) -> str:
    mode = st.radio(
        f"{label} Mode",
        ["Pilih dari daftar", "Manual"],
        horizontal=True,
        key=f"{key_prefix}_mode",
    )
    if mode == "Manual":
        return st.text_input(
            f"{label} Manual",
            key=f"{key_prefix}_manual",
            placeholder=f"Masukkan {label.lower()}...",
        ).strip()
    return st.selectbox(
        label,
        options,
        index=min(default_index, max(0, len(options) - 1)),
        key=f"{key_prefix}_select",
    )


def _airport_selector(label: str, airports: list[dict], default_idx: int, key_prefix: str, allow_multiple: bool = False):
    search = st.text_input(
        f"🔎 Cari {label}",
        placeholder="ICAO, IATA, nama bandara, atau kota...",
        key=f"{key_prefix}_search",
    )
    filtered = _filter_airports(airports, search)
    if not filtered:
        st.warning(f"Airport untuk pencarian '{search}' tidak ditemukan.")
        return [] if allow_multiple else None

    options = [_airport_label(a) for a in filtered]
    if allow_multiple:
        defaults = []
        # Alternate default tidak dipaksa karena destinasi kini unlimited.
        selected = st.multiselect(
            label,
            options,
            default=defaults,
            key=f"{key_prefix}_select",
            help="Pilih satu atau beberapa alternate. Anda juga dapat mencari berdasarkan ICAO/IATA/nama/kota.",
        )
        lookup = {opt: a for opt, a in zip(options, filtered)}
        return [lookup[x] for x in selected]

    idx = min(default_idx, len(options) - 1)
    selected = st.selectbox(label, options, index=idx, key=f"{key_prefix}_select")
    lookup = {opt: a for opt, a in zip(options, filtered)}
    return lookup[selected]


def render_flight_document_cadangan():
    st.markdown("## 📄 Flight Document Cadangan")
    st.caption(
        "Generator dokumen cadangan: METAR/TAF utama via BMKG Satu, fallback AviationWeather.gov, verifikasi manual, kop surat setiap halaman, dan preview PDF bergulir."
    )

    if "fdc_v4_result" not in st.session_state:
        st.session_state["fdc_v4_result"] = {}
    if "fdc_v4_last_errors" not in st.session_state:
        st.session_state["fdc_v4_last_errors"] = []

    airports, airport_warning = load_indonesia_airports()
    if airport_warning:
        st.info(f"ℹ️ {airport_warning}")

    forecaster_options = _get_forecaster_options()

    # --------------------------------------------------------
    # INPUT FLIGHT
    # --------------------------------------------------------
    left, right = st.columns([1.0, 1.35], gap="large")

    with left:
        st.markdown("### ✈️ INFORMASI PENERBANGAN")
        st.caption("Daftar cepat sesuai data yang Anda berikan, tetapi tetap tersedia pilihan manual.")

        c1, c2 = st.columns(2)
        with c1:
            flight_no = _select_or_manual("Flight No", QUICK_FLIGHT_NOS, 1, "fdc_v4_flight")
        with c2:
            airline = _select_or_manual("Airline", QUICK_AIRLINES, 1, "fdc_v4_airline")

        c3, c4 = st.columns(2)
        with c3:
            aircraft = st.text_input(
                "Aircraft / Type",
                value="A320",
                key="fdc_v4_aircraft",
                placeholder="Contoh: A320",
            ).strip()
        with c4:
            depart_at = st.text_input(
                "Depart At (UTC)",
                value="06:50 UTC",
                key="fdc_v4_depart",
                placeholder="Contoh: 06:50 UTC",
            ).strip()

        c5, c6 = st.columns(2)
        with c5:
            issue_date = st.date_input("Issued Date (UTC)", value=date.today(), key="fdc_v4_issue_date")
        with c6:
            issue_time = st.time_input(
                "Issued Time (UTC)",
                value=datetime.now(timezone.utc).time().replace(second=0, microsecond=0),
                key="fdc_v4_issue_time",
            )

        st.markdown("### 🧭 ROUTE & ALTERNATE")
        dep_default = next((i for i, a in enumerate(airports) if a.get("icao") == "WAMG"), 0)
        dest_default = next((i for i, a in enumerate(airports) if a.get("icao") == "WAAA"), min(1, len(airports) - 1))

        departure = _airport_selector("Departure", airports, dep_default, "fdc_v4_departure")
        destination = _airport_selector("Destination", airports, dest_default, "fdc_v4_destination")
        alternate_airports = _airport_selector("Alternate Airports", airports, 0, "fdc_v4_alternate", allow_multiple=True)

        # Opsi manual airport / ICAO bila nama tidak ada di katalog atau untuk override.
        manual_route_mode = st.checkbox(
            "✏️ Tambahkan airport/ICAO manual untuk route/alternate",
            value=False,
            key="fdc_v4_manual_route_enable",
        )
        manual_route_text = ""
        if manual_route_mode:
            manual_route_text = st.text_input(
                "ICAO tambahan (pisahkan koma/spasi)",
                key="fdc_v4_manual_route",
                placeholder="Contoh: WARR, WIII, WADD",
            ).strip().upper()

        st.markdown("### 👥 AUTHORIZED BY")
        shiftleader = st.text_input(
            "Shiftleader On Duty",
            value="RONI RIDWAN BANDANI",
            key="fdc_v4_shiftleader",
        ).strip()

        fc_mode = st.radio(
            "Forecaster Mode",
            ["Pilih dari data", "Manual"],
            horizontal=True,
            key="fdc_v4_forecaster_mode",
        )
        if fc_mode == "Manual":
            forecaster = st.text_input(
                "Forecaster On Duty (Manual)",
                key="fdc_v4_forecaster_manual",
            ).strip()
        else:
            forecaster = st.selectbox(
                "Forecaster On Duty",
                forecaster_options,
                key="fdc_v4_forecaster_select",
            )

        st.markdown("### 🌬️ WIND / TEMP")
        wind_fcst_hour = st.selectbox(
            "Valid Forecast Wind/Temp",
            WIND_TEMP_FCST_HOURS,
            index=0,
            format_func=lambda x: f"+{x:02d} jam",
            key="fdc_v4_wind_fcst_hour",
            help="Area E = Asia-Australia pada sumber AviationWeather.gov.",
        )

        # ----------------------------------------------------
        # BMKG SATU AUTHENTICATION
        # ----------------------------------------------------
        with st.expander("🔐 Akses BMKG Satu — METAR / TAF", expanded=False):
            st.caption("Kredensial hanya dipakai untuk sesi dashboard ini dan tidak ditulis ke file/database.")
            env_user = os.getenv("BMKGSATU_USERNAME", "")
            env_pass = os.getenv("BMKGSATU_PASSWORD", "")
            if "fdc_bmkg_satu_username" not in st.session_state:
                st.session_state["fdc_bmkg_satu_username"] = env_user
            if "fdc_bmkg_satu_password" not in st.session_state:
                st.session_state["fdc_bmkg_satu_password"] = env_pass
            st.text_input("Username BMKG Satu", key="fdc_bmkg_satu_username")
            st.text_input("Password BMKG Satu", type="password", key="fdc_bmkg_satu_password")
            if _bmkg_satu_token_valid():
                exp = _safe_str(st.session_state.get("fdc_bmkg_satu_exp"))
                st.success(f"✅ Token BMKG Satu aktif{f' sampai {exp}' if exp else ''}.")
            else:
                st.info("Belum login. Token akan diperoleh otomatis saat tombol pengambilan data ditekan.")

        # ----------------------------------------------------
        # FETCH BUTTON
        # ----------------------------------------------------
        st.markdown("### 🔄 DATA OTOMATIS")
        fetch = st.button(
            "🚀 AMBIL / PERBARUI DATA PENERBANGAN & METEOROLOGI",
            use_container_width=True,
            type="primary",
            key="fdc_v4_fetch_btn",
        )

        if fetch:
            selected_airports: list[dict] = []
            if departure:
                selected_airports.append(departure)
            if destination:
                selected_airports.append(destination)
            selected_airports.extend(alternate_airports)

            # Manual ICAO tambahan.
            if manual_route_text:
                for token in re.split(r"[\s,;]+", manual_route_text):
                    token = token.strip().upper()
                    if re.fullmatch(r"[A-Z0-9]{4}", token):
                        existing = next((a for a in airports if a.get("icao") == token), None)
                        if existing:
                            selected_airports.append(existing)
                        else:
                            selected_airports.append(
                                {
                                    "ident": token,
                                    "icao": token,
                                    "iata": "",
                                    "name": f"Manual ICAO {token}",
                                    "municipality": "",
                                }
                            )

            # Deduplicate, tetapi pertahankan urutan route.
            unique_airports: list[dict] = []
            seen = set()
            for a in selected_airports:
                key = (a.get("icao") or a.get("ident") or "").upper()
                if key and key not in seen:
                    unique_airports.append(a)
                    seen.add(key)

            icaos = [a.get("icao", "") for a in unique_airports if re.fullmatch(r"[A-Z0-9]{4}", str(a.get("icao", "")).upper())]
            # Sumber utama: BMKG Satu. Fallback: AviationWeather.gov.
            bmkg_user = st.session_state.get("fdc_bmkg_satu_username", "")
            bmkg_pass = st.session_state.get("fdc_bmkg_satu_password", "")
            bmkg_map, bmkg_errors = fetch_bmkg_satu_metar_taf(icaos, issue_date, bmkg_user, bmkg_pass)
            awc_map, awc_errors = fetch_awc_metar_taf(icaos)

            aero_rows = []
            for a in unique_airports:
                icao = _safe_str(a.get("icao")).upper()
                bm = bmkg_map.get(icao, {})
                aw = awc_map.get(icao, {})

                metar = bm.get("metar") or aw.get("metar") or ""
                taf = bm.get("taf") or aw.get("taf") or ""
                metar_source = "BMKG Satu" if bm.get("metar") else ("AviationWeather.gov" if aw.get("metar") else "Manual/Belum tersedia")
                taf_source = "BMKG Satu" if bm.get("taf") else ("AviationWeather.gov" if aw.get("taf") else "Manual/Belum tersedia")

                aero_rows.append(
                    {
                        "icao": icao or a.get("ident", "-"),
                        "name": a.get("name", a.get("ident", "-")),
                        "municipality": a.get("municipality", ""),
                        "metar": metar,
                        "metar_source": metar_source,
                        "taf": taf,
                        "taf_source": taf_source,
                    }
                )

            products, product_errors = fetch_products(issue_date, int(issue_time.hour), int(wind_fcst_hour))

            st.session_state["fdc_v4_result"] = {
                "aerodrome_rows": aero_rows,
                "products": products,
                "fetched_at": datetime.now(timezone.utc).strftime("%d %b %Y %H:%M UTC"),
                "flight_no": flight_no,
                "airline": airline,
                "shiftleader": shiftleader,
                "forecaster": forecaster,
            }
            st.session_state["fdc_v4_last_errors"] = bmkg_errors + awc_errors + product_errors
            st.session_state["fdc_v4_weather_source"] = "BMKG Satu → AviationWeather.gov → Manual"

        # ----------------------------------------------------
        # VERIFICATION / EDITOR
        # ----------------------------------------------------
        result = st.session_state["fdc_v4_result"]
        if result.get("aerodrome_rows"):
            st.markdown("### ✅ VERIFIKASI METAR / TAF")
            st.info("Urutan sumber otomatis: BMKG Satu → AviationWeather.gov → Manual. Setiap report tetap dapat diedit/diisi manual sebelum PDF dibuat.")
            st.caption(
                f"Data terakhir diperbarui: {result.get('fetched_at', '-')} — sumber: {st.session_state.get('fdc_v4_weather_source', 'BMKG Satu → AviationWeather.gov → Manual')}."
            )
            edited = st.data_editor(
                pd.DataFrame(result["aerodrome_rows"]),
                use_container_width=True,
                hide_index=True,
                num_rows="fixed",
                key="fdc_v4_weather_editor",
                column_config={
                    "icao": st.column_config.TextColumn("ICAO", disabled=True),
                    "name": st.column_config.TextColumn("Bandara", disabled=True),
                    "municipality": st.column_config.TextColumn("Kota", disabled=True),
                    "metar": st.column_config.TextColumn("METAR / SPECI", width="large"),
                    "metar_source": st.column_config.TextColumn("Sumber METAR", disabled=True, width="small"),
                    "taf": st.column_config.TextColumn("TAF / TAFOR", width="large"),
                    "taf_source": st.column_config.TextColumn("Sumber TAF", disabled=True, width="small"),
                },
            )
            result["aerodrome_rows"] = edited.to_dict("records")
            st.session_state["fdc_v4_result"] = result

        if st.session_state.get("fdc_v4_last_errors"):
            with st.expander("⚠️ Ada sumber yang gagal diambil", expanded=False):
                for err in st.session_state["fdc_v4_last_errors"]:
                    st.write(f"• {err}")

    # --------------------------------------------------------
    # PAYLOAD + PDF
    # --------------------------------------------------------
    departure_code = departure.get("icao") if departure else "-"
    destination_code = destination.get("icao") if destination else "-"
    departure_name = departure.get("name") if departure else "Departure"
    destination_name = destination.get("name") if destination else "Destination"

    route = f"{departure_code} — {departure_name}  →  {destination_code} — {destination_name}"
    alternate_codes = []
    alternate_full = []
    for a in alternate_airports:
        code = a.get("icao") or a.get("ident")
        if code:
            alternate_codes.append(str(code).upper())
            alternate_full.append(f"{str(code).upper()} — {a.get('name', '-')}")

    if manual_route_text:
        for token in re.split(r"[\s,;]+", manual_route_text):
            token = token.strip().upper()
            if re.fullmatch(r"[A-Z0-9]{4}", token) and token not in alternate_codes and token not in {departure_code, destination_code}:
                alternate_codes.append(token)
                alternate_full.append(token)

    alternate_text = "  ".join(alternate_codes) if alternate_codes else "-"

    payload = {
        "flight_no": flight_no or "-",
        "airline": airline or "-",
        "depart_at": depart_at or "-",
        "issued_at": f"{issue_date:%d %b %Y} {issue_time:%H:%M} UTC",
        "aircraft": aircraft or "-",
        "route": route,
        "alternate": alternate_text,
        "alternate_codes": alternate_codes,
        "shiftleader": shiftleader or "-",
        "forecaster": forecaster or "-",
        "aerodrome_rows": st.session_state["fdc_v4_result"].get("aerodrome_rows", []),
        "products": st.session_state["fdc_v4_result"].get("products", []),
    }

    # PDF dibuat setelah data terbaru tersedia.
    pdf_bytes, preview_images = _make_pdf(payload, return_previews=True)

    with right:
        st.markdown("### 👁️ PREVIEW FLIGHT DOCUMENT")
        st.caption(
            "Preview ditampilkan sebagai lembar gambar yang dapat digulir; tidak menggunakan iframe PDF dan tidak membutuhkan PyMuPDF."
        )

        file_stub = re.sub(r"[^A-Za-z0-9_-]+", "_", flight_no or "FLIGHT")
        file_name = f"BMKG-FD-{issue_date:%y%m}-{file_stub}.pdf"
        st.download_button(
            "⬇️ DOWNLOAD FLIGHT DOCUMENT PDF",
            data=pdf_bytes,
            file_name=file_name,
            mime="application/pdf",
            use_container_width=True,
            key="fdc_v4_download",
        )

        # ----------------------------------------------------
        # WORD EXPORT
        # ----------------------------------------------------
        if DOCX_AVAILABLE:
            try:
                docx_bytes = _make_docx(payload)
                word_name = f"BMKG-FD-{issue_date:%y%m}-{file_stub}.docx"
                st.download_button(
                    "📝 DOWNLOAD FLIGHT DOCUMENT WORD",
                    data=docx_bytes,
                    file_name=word_name,
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True,
                    key="fdc_v4_download_word",
                )
            except Exception as exc:
                st.warning(f"Word belum dapat dibuat: {exc}")
        else:
            st.info("📄 Menu Word membutuhkan library `python-docx`. Instal dengan `pip install python-docx`.")

        if preview_images:
            st.components.v1.html(
                _build_preview_html(preview_images),
                height=930,
                scrolling=False,
            )
        else:
            st.info("Preview belum tersedia.")

        # Ringkasan sumber yang akan masuk ke dokumen.
        st.markdown("### 🧾 KOP SURAT")
        if _load_kop_surat():
            st.success("Kop surat terdeteksi dan akan dipasang pada setiap halaman PDF.")
        else:
            st.info("Kop surat belum dipasang. Letakkan file `kop_surat.png` di folder modul ini untuk menampilkannya pada setiap halaman.")

        st.markdown("### 🌐 SUMBER PRODUK OTOMATIS")
        st.markdown(
            f"- **METAR/TAF:** BMKG Satu API → AviationWeather.gov Data API → Manual\n"
            f"- **Wind/Temp Area E Asia-Australia:** `{_awc_wind_temp_url(390, int(wind_fcst_hour))}`\n"
            f"- **Satelit:** `{BMKG_SATELLITE_URL}`\n"
            f"- **Medium SIGWX:** `{build_medium_sigwx_url(issue_date, int(issue_time.hour))}`\n"
            f"- **High SIGWX:** `{AWC_HIGH_SIGWX_URL}`"
        )


__all__ = ["render_flight_document_cadangan"]
