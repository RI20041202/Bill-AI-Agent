
import base64
import hashlib
import json
import os
import re
import time
from datetime import datetime
from io import BytesIO
from pathlib import Path

import pandas as pd
import requests
import streamlit as st
from openai import OpenAI
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from config_store import PRODUCTION_MODEL, app_home, config_path, load_user_config, save_user_config
from tally_party import (
    PARTY_MAP_FILENAME,
    classify_party,
    fetch_party_index,
    find_ledger,
    load_party_map,
    party_match_key,
    remember_party_mapping,
    xml_escape,
)


st.set_page_config(page_title="Purchase Bill Agent", layout="wide")

MIME_TYPE_MAP = {
    ".pdf": "application/pdf",
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".webp": "image/webp",
    ".tif": "image/tiff",
    ".tiff": "image/tiff",
}

VOUCHER_TYPES = ["Purchase", "Sales", "Credit Note", "Debit Note"]

VOUCHER_RULES = {
    "Purchase":    {"party_dr": False, "account": "purchase", "tax": "input",  "group": "Sundry Creditors"},
    "Debit Note":  {"party_dr": True,  "account": "purchase", "tax": "input",  "group": "Sundry Creditors"},
    "Sales":       {"party_dr": True,  "account": "sales",    "tax": "output", "group": "Sundry Debtors"},
    "Credit Note": {"party_dr": False, "account": "sales",    "tax": "output", "group": "Sundry Debtors"},
}

MAX_ROUND_OFF = 2.0

UNIT_ALIASES = {
    "": "nos", "no": "nos", "nos": "nos", "pcs": "nos", "pc": "nos", "piece": "nos",
    "pieces": "nos", "number": "nos", "numbers": "nos", "unit": "nos", "units": "nos",
    "each": "nos", "ea": "nos",
}

DATE_FORMATS = (
    "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%Y/%m/%d", "%d-%b-%Y", "%d %b %Y",
    "%d-%m-%y", "%d/%m/%y", "%d.%m.%Y", "%d %B %Y", "%d-%B-%Y", "%b %d, %Y",
    "%B %d, %Y", "%d-%b-%y", "%Y%m%d",
)

GSTIN_RE = re.compile(r"^\d{2}[A-Z]{5}\d{4}[A-Z][A-Z\d]Z[A-Z\d]$")

CONFIG_KEY_MAP = {
    "OPENAI_API_KEY": "openai_api_key",
    "MY_BUSINESS_NAMES": "my_business_names",
    "MY_GSTIN": "my_gstin",
    "TALLY_FY_FROM": "tally_fy_from",
    "TALLY_FY_TO": "tally_fy_to",
}


def _get_setting(name: str, default: str = "") -> str:
    """Read env, then user_config.json, then Streamlit secrets."""
    val = os.getenv(name, "")
    if not val:
        cfg_key = CONFIG_KEY_MAP.get(name, name.lower())
        val = str(load_user_config().get(cfg_key, "") or "")
    if not val:
        try:
            val = st.secrets.get(name, "")
        except Exception:
            val = ""
    return str(val or default)


def _render_first_run_setup(existing: dict) -> None:
    st.title("Purchase Bill AI Agent — Setup")
    st.write(
        "Enter your settings once. They are saved next to the app as "
        f"`{config_path().name}` and will not be asked again on this PC. "
        "Use the sidebar later if you need to change them."
    )
    st.caption(f"Config file: `{config_path()}`")

    with st.form("first_run_setup"):
        st.subheader("OpenAI")
        api_key_in = st.text_input(
            "OpenAI API Key",
            value=existing.get("openai_api_key", ""),
            type="password",
            help="Required for PDF / image invoice extraction.",
        )
        st.caption(f"Extraction model is fixed to `{PRODUCTION_MODEL}`.")

        st.subheader("TallyPrime")
        company_in = st.text_input(
            "Tally Company Name",
            value=existing.get("tally_company") or "Enterprise-Infotech",
        )
        url_in = st.text_input(
            "Tally Server URL",
            value=existing.get("tally_url") or "http://localhost:9000",
        )
        gstin_in = st.text_input(
            "Your GSTIN",
            value=existing.get("my_gstin", ""),
            help="Used to detect whether you are the buyer or seller on an invoice.",
        )
        names_in = st.text_input(
            "Extra business names (comma-separated)",
            value=existing.get("my_business_names", ""),
            help="Optional aliases that also identify your company on invoices.",
        )
        fy_from_in = st.text_input(
            "Financial year from (YYYYMMDD)",
            value=existing.get("tally_fy_from", ""),
            placeholder="20250401",
        )
        fy_to_in = st.text_input(
            "Financial year to (YYYYMMDD)",
            value=existing.get("tally_fy_to", ""),
            placeholder="20260331",
        )

        st.subheader("Review")
        confidence_in = st.slider(
            "Low confidence threshold",
            min_value=0,
            max_value=100,
            value=int(existing.get("confidence_threshold") or 70),
            help="Invoices at or below this score are flagged. Every invoice still needs a human Reviewed tick before Push to Tally.",
        )

        submitted = st.form_submit_button("Save and continue", type="primary")

    if not submitted:
        st.stop()

    if not api_key_in.strip():
        st.error("OpenAI API Key is required to finish setup.")
        st.stop()

    save_user_config(
        {
            "setup_complete": True,
            "openai_api_key": api_key_in.strip(),
            "tally_company": company_in.strip() or "Enterprise-Infotech",
            "tally_url": url_in.strip() or "http://localhost:9000",
            "my_gstin": re.sub(r"\s", "", gstin_in).upper(),
            "my_business_names": names_in.strip(),
            "tally_fy_from": fy_from_in.strip(),
            "tally_fy_to": fy_to_in.strip(),
            "confidence_threshold": int(confidence_in),
        }
    )
    st.success("Settings saved. Loading the app...")
    st.rerun()


user_cfg = load_user_config()
force_setup = st.session_state.pop("force_setup", False)
if force_setup or not user_cfg.get("setup_complete"):
    _render_first_run_setup(user_cfg)

st.title("Purchase Bill AI Agent")

api_key = os.getenv("OPENAI_API_KEY", "") or str(user_cfg.get("openai_api_key") or "")
if not api_key:
    try:
        api_key = st.secrets["OPENAI_API_KEY"]
    except Exception:
        pass

tally_company = str(user_cfg.get("tally_company") or "Enterprise-Infotech")
tally_url = str(user_cfg.get("tally_url") or "http://localhost:9000")
confidence_threshold = int(user_cfg.get("confidence_threshold") or 70)

with st.sidebar:
    st.header("Settings")
    if api_key:
        st.success("API key loaded")
    else:
        st.error("API key missing — open Setup to add it.")
    st.caption(f"Model: `{PRODUCTION_MODEL}` (fixed)")
    st.caption(f"Tally company: {tally_company}")
    st.caption(f"Tally URL: {tally_url}")
    st.caption(f"Confidence flag ≤ {confidence_threshold}%")
    st.info("Every invoice must be marked Reviewed before Push to Tally.")

    if st.button("Edit setup"):
        st.session_state["force_setup"] = True
        st.rerun()

    if st.button("Clear cache & reset"):
        st.cache_data.clear()
        st.session_state.pop("push_log", None)
        st.session_state.pop("reviewed_map", None)
        st.rerun()

    if st.button("Forget previously read invoices"):
        try:
            (app_home() / "seen_invoices.json").unlink(missing_ok=True)
        except OSError:
            pass
        st.success("Record cleared. Previously read invoices can be uploaded again.")


_extra_names = [n.strip() for n in _get_setting("MY_BUSINESS_NAMES").split(",") if n.strip()]

CFG = {
    "company": tally_company,
    "url": tally_url,
    "my_names": [tally_company] + _extra_names,
    "my_gstin": re.sub(r"\s", "", _get_setting("MY_GSTIN")).upper(),
    "purchase_ledger": "Purchase",
    "sales_ledger": "Sales",
    "input": ["CGST Input", "SGST Input", "IGST Input"],
    "output": ["CGST Output", "SGST Output", "IGST Output"],
    "round_off_ledger": "Round Off",
    "fy_from": _get_setting("TALLY_FY_FROM").strip(),
    "fy_to": _get_setting("TALLY_FY_TO").strip(),
}



def s(value) -> str:
    """Safe string: None / NaN -> '' ."""
    if value is None:
        return ""
    if isinstance(value, float) and value != value:
        return ""
    return str(value).strip()


def to_float(value, default=0.0):
    """Parse numbers like '400', '400 nos', '1,200.00'."""
    if value is None:
        return default
    if isinstance(value, (int, float)):
        return default if value != value else float(value)
    m = re.search(r"-?\d+(?:\.\d+)?", str(value).replace(",", ""))
    return float(m.group()) if m else default


def money(value) -> float:
    if value is None:
        return 0.0
    cleaned = str(value).replace(",", "").replace("₹", "").replace("INR", "").replace("Rs.", "").strip()
    try:
        result = round(float(cleaned), 2)
    except ValueError:
        return 0.0
    return 0.0 if result != result else result


def normalize_confidence(value, default=50):
    try:
        score = float(value)
    except (TypeError, ValueError):
        return default
    return int(max(0, min(100, round(score))))


STRUCTURED_SUFFIXES = {".json", ".xlsx", ".xls", ".csv"}


def is_structured_file(filename: str) -> bool:
    return Path(filename).suffix.lower() in STRUCTURED_SUFFIXES


def fmt_qty(qty: float) -> str:
    return ("%f" % qty).rstrip("0").rstrip(".") or "0"


def normalize_unit(unit: str) -> str:
    key = s(unit).lower().rstrip(".")
    return UNIT_ALIASES.get(key, key) or "nos"


def parse_date(value):
    text = s(value)
    if not text:
        return None
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            continue
    return None


def tally_date(value):
    """Tally needs YYYYMMDD. Returns None if the date cannot be understood."""
    dt = parse_date(value)
    return dt.strftime("%Y%m%d") if dt else None


def pick(d, *keys, default=None):
    """First non-empty value among several possible key names."""
    if not isinstance(d, dict):
        return default
    for k in keys:
        if k in d and d[k] not in (None, ""):
            return d[k]
    return default


def pick_money(dicts, keys, default=0.0):
    for d in dicts:
        if isinstance(d, dict):
            for k in keys:
                if d.get(k) not in (None, ""):
                    return money(d[k])
    return default


def show_editor(df, **kwargs):
    """st.data_editor that works on old and new Streamlit versions."""
    try:
        return st.data_editor(df, width="stretch", **kwargs)
    except Exception:
        return st.data_editor(df, use_container_width=True, **kwargs)


# Voucher-type 
_STOP_WORDS = {"pvt", "private", "ltd", "limited", "llp", "inc", "co", "company", "the", "and", "m", "s", "ms"}


def _tokens(name: str):
    return [t for t in re.findall(r"[a-z0-9]+", s(name).lower()) if t not in _STOP_WORDS]


def names_match(a: str, b: str) -> bool:
    ta, tb = _tokens(a), _tokens(b)
    if not ta or not tb:
        return False
    ja, jb = "".join(ta), "".join(tb)
    if ja == jb:
        return True
    if len(ja) >= 5 and len(jb) >= 5 and (ja in jb or jb in ja):
        return True
    sa, sb = set(ta), set(tb)
    return len(sa & sb) / len(sa | sb) >= 0.6


def _is_me(name: str, gstin: str) -> bool:
    my_gstin = CFG["my_gstin"]
    if my_gstin and re.sub(r"\s", "", s(gstin)).upper() == my_gstin:
        return True
    return any(names_match(name, mine) for mine in CFG["my_names"])


def detect_kind(text: str) -> str:
    t = s(text).lower()
    if "credit" in t:
        return "credit_note"
    if "debit" in t:
        return "debit_note"
    if "sale" in t:
        return "sales"
    if "purchase" in t:
        return "purchase"
    return "invoice"


def resolve_voucher(kind, seller, buyer):
    """
    seller / buyer are (name, gstin) tuples.
    Returns (voucher_type, party_name, party_gstin, note).
    """
    seller_me = _is_me(*seller)
    buyer_me = _is_me(*buyer)
    note_kind = kind in ("credit_note", "debit_note")

    if buyer_me and not seller_me:
        vt = "Debit Note" if note_kind else "Purchase"
        return vt, seller[0], seller[1], "You are the buyer on this document."
    if seller_me and not buyer_me:
        vt = "Credit Note" if note_kind else "Sales"
        return vt, buyer[0], buyer[1], "You are the seller on this document."

    # Could not identify
    warn = "Could not match your business name/GSTIN on this document - please verify the voucher type."
    if kind == "sales":
        return "Sales", buyer[0], buyer[1], warn
    if kind == "purchase":
        return "Purchase", seller[0], seller[1], warn
    if note_kind:
        return "Debit Note", seller[0], seller[1], warn
    return "Purchase", seller[0], seller[1], warn



def _party(obj):
    if isinstance(obj, dict):
        name = pick(obj, "name", "legal_name", "trade_name", "company_name", default="")
        gstin = pick(obj, "gstin", "gst_number", "gst_no", "GSTIN", default="")
        return s(name), s(gstin)
    if obj:
        return s(obj), ""
    return "", ""


def normalize_invoice(raw: dict, filename: str):
    """Returns (summary_row_dict, [item_row_dict, ...])."""
    seller = _party(pick(raw, "seller", "supplier", "vendor", "from"))
    if not seller[0]:
        seller = (
            s(pick(raw, "seller_name", "supplier_name", "vendor_name", default="")),
            s(pick(raw, "seller_gstin", "supplier_gstin", "vendor_gstin", default="")),
        )
    buyer = _party(pick(raw, "buyer", "customer", "bill_to", "recipient", "to"))
    if not buyer[0]:
        buyer = (
            s(pick(raw, "buyer_name", "customer_name", "bill_to_name", default="")),
            s(pick(raw, "buyer_gstin", "customer_gstin", "bill_to_gstin", default="")),
        )

    totals = raw.get("printed_totals") if isinstance(raw.get("printed_totals"), dict) else {}
    srcs = [totals, raw]
    taxable = pick_money(srcs, ("taxable_total", "taxable_value", "taxable_amount", "subtotal"))
    cgst = pick_money(srcs, ("cgst", "cgst_amount"))
    sgst = pick_money(srcs, ("sgst", "sgst_amount"))
    igst = pick_money(srcs, ("igst", "igst_amount"))
    total = pick_money(srcs, ("grand_total", "total_amount", "invoice_total", "total"))

    invoice_number = s(pick(raw, "invoice_number", "invoice_no", "bill_number", "document_number", default=""))
    date_raw = s(pick(raw, "invoice_date", "date", "bill_date", default=""))
    dt = parse_date(date_raw)
    invoice_date = dt.strftime("%Y-%m-%d") if dt else date_raw

    items = []
    for it in pick(raw, "lines", "items", "line_items", default=[]) or []:
        if not isinstance(it, dict):
            continue
        qty = to_float(pick(it, "quantity", "qty", default=1), 1.0) or 1.0
        amount = pick_money([it], ("taxable_amount", "line_amount", "amount", "taxable_value"))
        rate = pick_money([it], ("rate", "unit_price", "price"))
        if rate == 0 and amount > 0 and qty > 0:
            rate = round(amount / qty, 2)
        items.append(
            {
                "Source File": filename,
                "Invoice Number": invoice_number,
                "Item Description": s(pick(it, "description", "item_description", "name", "item", default="")),
                "HSN/SAC": s(pick(it, "hsn_sac", "hsn", "sac", default="")),
                "Quantity": qty,
                "Unit": normalize_unit(pick(it, "unit", "uom", default="nos")),
                "Unit Price (₹)": rate,
                "Line Amount (₹)": amount,
            }
        )

    if taxable == 0 and items:
        taxable = round(sum(i["Line Amount (₹)"] for i in items), 2)
    if total == 0:
        total = round(taxable + cgst + sgst + igst, 2)

    kind = detect_kind(pick(raw, "document_kind", "document_type", "voucher_type", "type", default="invoice"))
    vt, party_name, party_gstin, note = resolve_voucher(kind, seller, buyer)

    if not seller[0] and not buyer[0]:
        explicit = s(pick(raw, "voucher_type", default=""))
        if explicit.title() in VOUCHER_TYPES:
            vt = explicit.title()
            note = "Voucher type taken from the file."

    confidence = normalize_confidence(pick(raw, "confidence", default=50), default=50)
    confidence_reason = s(pick(raw, "confidence_reason", default=""))
    if not confidence_reason and confidence >= 95:
        confidence_reason = "High confidence extraction"

    summary = {
        "Source File": filename,
        "Voucher Type": vt,
        "Party Name": party_name or "Unknown Party",
        "Party GSTIN": party_gstin,
        "Invoice Number": invoice_number,
        "Invoice Date": invoice_date,
        "Taxable Value (₹)": taxable,
        "CGST (₹)": cgst,
        "SGST (₹)": sgst,
        "IGST (₹)": igst,
        "Invoice Total (₹)": total,
        "Confidence (%)": confidence,
        "Confidence Reason": confidence_reason,
        "Detection Note": note,
        "Detected Headers": " | ".join([s(v) for v in raw.get("_source_headers", []) if s(v)]),
        "Detected Mapping": " ; ".join([s(v) for v in raw.get("_mapped_headers", []) if s(v)]),
    }
    return summary, items



def _invoices_from_json_obj(data):
    if isinstance(data, dict):
        if isinstance(data.get("invoices"), list):
            return [d for d in data["invoices"] if isinstance(d, dict)]
        return [data]
    if isinstance(data, list):
        return [d for d in data if isinstance(d, dict)]
    return []


def parse_json_file(file_bytes: bytes):
    data = json.loads(file_bytes.decode("utf-8-sig"))
    return _invoices_from_json_obj(data)


def _parse_model_json_text(text: str):
    text = text.strip()
    if text.startswith("```"):
        text = re.sub(r"^```(?:json)?\s*", "", text)
        text = re.sub(r"\s*```$", "", text)
    return _invoices_from_json_obj(json.loads(text))


EXTRACTION_PROMPT = """
You are an expert Indian accounts clerk. Read this document. It may contain ONE or SEVERAL
tax invoices, bills, credit notes or debit notes. Return ONLY valid JSON in exactly this shape:

{
  "invoices": [
    {
      "document_kind": "invoice | credit_note | debit_note",
      "seller_name": "Name of the business that ISSUED the document (letterhead / supplier)",
      "seller_gstin": "15-character GSTIN of the seller or empty string",
      "buyer_name": "Name in Bill To / Buyer / Consignee",
      "buyer_gstin": "15-character GSTIN of the buyer or empty string",
      "invoice_number": "Invoice / Bill / Note number exactly as printed",
      "invoice_date": "YYYY-MM-DD",
      "taxable_value": 0.0,
      "cgst": 0.0,
      "sgst": 0.0,
      "igst": 0.0,
      "total_amount": 0.0,
      "confidence": 85,
      "confidence_reason": "Brief note on clarity/ambiguity of the extraction",
      "items": [
        {
          "description": "Item or charge description",
          "hsn_sac": "HSN/SAC code or empty string",
          "quantity": 1.0,
          "unit": "nos",
          "unit_price": 0.0,
          "line_amount": 0.0
        }
      ]
    }
  ]
}

Rules:
- document_kind: use credit_note if the title says Credit Note, debit_note if it says Debit Note, otherwise invoice.
- seller is who issued the document; buyer is who it is billed to. Never swap them.
- Numbers must be plain numbers: no currency symbols, no commas, no units (quantity is "400", not "400 nos").
- line_amount is the taxable amount of that line AFTER discount and BEFORE GST.
- Include extra charges (freight, packing, P&F, installation) as separate items when they are charged before tax.
- If GST is shown per line, add them up into the invoice-level cgst / sgst / igst.
- CGST+SGST apply for same-state supply (then igst = 0). IGST applies for inter-state supply (then cgst = sgst = 0).
- total_amount is the final payable grand total printed on the document (after round off).
- Convert invoice_date to YYYY-MM-DD.
- confidence must be an integer from 0 to 100 reflecting how sure you are about the extraction.
- Lower confidence when text is blurry, fields are missing, amounts don't reconcile, or GST type is unclear.
- confidence_reason should be a short human-readable explanation.
- Do not invent data. Use "" for unknown text and 0.0 for unknown numbers.
"""



HEADER_ALIASES = {
    "supplier_name": [
        "supplier name", "supplier", "vendor", "vendor name", "party name", "party",
        "seller", "seller name",
    ],
    "supplier_gstin": [
        "supplier gstin", "gstin", "gst no", "gst number", "gstin uin", "vendor gstin", "party gstin",
    ],
    "buyer_name": ["buyer name", "buyer", "customer", "bill to", "customer name"],
    "buyer_gstin": ["buyer gstin", "customer gstin", "bill to gstin"],
    "invoice_number": [
        "invoice number", "invoice no", "invoice #", "inv no", "inv no:", "bill number", "bill no", "invoice",
    ],
    "invoice_date": [
        "invoice date", "bill date", "date", "dated", "inv date", "date of invoice",
        "created at", "order date", "invoice created",
    ],
    "taxable_value": [
        "taxable value", "taxable amount", "taxable amt", "taxable total", "taxable", "subtotal", "sub total", "net amount",
    ],
    "cgst": ["cgst", "cgst amount", "cgst amt", "cgst value"],
    "sgst": ["sgst", "sgst amount", "sgst amt", "sgst value"],
    "igst": ["igst", "igst amount", "igst amt", "igst value"],
    "total_amount": [
        "invoice total", "grand total", "total amount", "total", "amount", "net payable", "bill amount", "invoice value",
    ],
    "item_description": [
        "item description", "description", "item", "product", "particulars", "item name",
    ],
    "hsn_sac": ["hsn sac", "hsn", "sac", "hsn code"],
    "quantity": ["quantity", "qty", "qnty"],
    "unit": ["unit", "uom"],
    "unit_price": ["unit price", "rate", "price", "unit rate"],
    "line_amount": ["line amount", "amount", "line total", "taxable amount", "value"],
    "voucher_type": ["voucher type", "document kind", "document type", "type"],
}


def _norm_col(name) -> str:
    return (
        str(name).strip().lower()
        .replace("_", " ").replace("-", " ").replace("/", " ")
        .replace("₹", "").replace("(", " ").replace(")", " ").replace(".", " ")
    )


def _collapse_spaces(text: str) -> str:
    return " ".join(text.split())


HEADER_CACHE_PATH = app_home() / "header_map_cache.json"


def _load_header_cache() -> dict:
    try:
        return json.loads(HEADER_CACHE_PATH.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return {}


def _save_header_cache(cache: dict) -> None:
    try:
        HEADER_CACHE_PATH.write_text(json.dumps(cache, indent=2), encoding="utf-8")
    except OSError:
        pass


def _map_headers_with_ai(columns, key: str) -> dict:
    """Ask OpenAI to map column headers to known fields. Sends header names only, never data rows."""
    if not key:
        return {}
    originals = {str(c): c for c in columns}
    names = sorted(originals.keys())
    cache_key = "v2|" + "|".join(names)
    cache = _load_header_cache()
    if cache_key not in cache:
        fields = list(HEADER_ALIASES.keys())
        prompt = (
            "You map spreadsheet column headers to invoice fields. "
            f"Allowed fields: {', '.join(fields)}. "
            'Return JSON: {"mapping": {"<header>": "<field>"}}. '
            "Use only headers from the list and fields from the allowed list. "
            "Leave out any tax RATE column such as 'CGST %' or 'GST %'. "
            "Leave out anything you are not sure about.\n"
            f"Headers: {json.dumps(names)}"
        )
        try:
            client = OpenAI(api_key=key, timeout=30.0)
            resp = client.chat.completions.create(
                model=PRODUCTION_MODEL,
                messages=[{"role": "user", "content": prompt}],
                response_format={"type": "json_object"},
            )
            data = json.loads(resp.choices[0].message.content or "{}")
            raw = data.get("mapping", {}) if isinstance(data, dict) else {}
        except Exception:
            return {}
        valid = {}
        for header, field in raw.items():
            if header not in originals or field not in fields:
                continue
            if "%" in header or "rate" in header.lower():
                continue  # safety net: rate columns are never amounts
            header_key = _collapse_spaces(_norm_col(header))
            if header_key in {"tax", "taxes", "gst", "gst tax"} and field in {"cgst", "sgst", "igst"}:
                continue
            valid.setdefault(field, header)
        cache[cache_key] = valid
        _save_header_cache(cache)
    return {field: originals[h] for field, h in cache[cache_key].items() if h in originals}


def _map_columns(columns) -> dict:
    normalized = {_collapse_spaces(_norm_col(c)): c for c in columns}
    mapping = {}
    for field, aliases in HEADER_ALIASES.items():
        for alias in aliases:
            key = _collapse_spaces(alias)
            if key in normalized:
                mapping[field] = normalized[key]
                break
    if len(mapping) < len(HEADER_ALIASES):
        for field, col in _map_headers_with_ai(columns, api_key).items():
            mapping.setdefault(field, col)

    if "invoice_number" not in mapping and "name" in normalized:
        mapping["invoice_number"] = normalized["name"]

    return mapping


def _cell_str(value) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    if isinstance(value, pd.Timestamp):
        return value.strftime("%Y-%m-%d")
    text = str(value).strip()
    if text.lower() in {"nan", "none", "nat"}:
        return ""
    return text


def _row_get(row, mapping, field, default=""):
    col = mapping.get(field)
    if not col:
        return default
    return row.get(col, default)


def _dataframe_looks_like_items(mapping: dict) -> bool:
    return "item_description" in mapping and "invoice_number" not in mapping


def _dataframe_looks_like_invoices(mapping: dict) -> bool:
    return any(
        field in mapping
        for field in ("invoice_number", "supplier_name", "total_amount", "taxable_value", "party name")
    ) or "supplier_name" in mapping


def _raw_from_tabular_row(row, mapping, items, source_label: str):
    seller_name = _cell_str(_row_get(row, mapping, "supplier_name", ""))
    seller_gstin = _cell_str(_row_get(row, mapping, "supplier_gstin", ""))
    buyer_name = _cell_str(_row_get(row, mapping, "buyer_name", ""))
    buyer_gstin = _cell_str(_row_get(row, mapping, "buyer_gstin", ""))
    taxable = money(_row_get(row, mapping, "taxable_value", 0))
    cgst = money(_row_get(row, mapping, "cgst", 0))
    sgst = money(_row_get(row, mapping, "sgst", 0))
    igst = money(_row_get(row, mapping, "igst", 0))
    total = money(_row_get(row, mapping, "total_amount", taxable + cgst + sgst + igst))
    raw_items = items
    if raw_items is None:
        raw_items = []
        desc = _cell_str(_row_get(row, mapping, "item_description", ""))
        if desc:
            raw_items.append(
                {
                    "description": desc,
                    "hsn_sac": _cell_str(_row_get(row, mapping, "hsn_sac", "")),
                    "quantity": to_float(_row_get(row, mapping, "quantity", 1), 1.0) or 1.0,
                    "unit": _cell_str(_row_get(row, mapping, "unit", "nos")) or "nos",
                    "unit_price": money(_row_get(row, mapping, "unit_price", 0)),
                    "line_amount": money(_row_get(row, mapping, "line_amount", 0)),
                }
            )
    header_pairs = []
    for field in sorted(mapping):
        mapped_header = mapping.get(field)
        if mapped_header is None:
            continue
        header_pairs.append(f"{field}<-{mapped_header}")
    return {
        "document_kind": _cell_str(_row_get(row, mapping, "voucher_type", "invoice")) or "invoice",
        "seller_name": seller_name,
        "seller_gstin": seller_gstin,
        "buyer_name": buyer_name,
        "buyer_gstin": buyer_gstin,
        "invoice_number": _cell_str(_row_get(row, mapping, "invoice_number", "")),
        "invoice_date": _cell_str(_row_get(row, mapping, "invoice_date", "")),
        "taxable_value": taxable,
        "cgst": cgst,
        "sgst": sgst,
        "igst": igst,
        "total_amount": total,
        "confidence": 95,
        "confidence_reason": f"Parsed from {source_label}",
        "_source_headers": [_cell_str(c) for c in row.index.tolist()],
        "_mapped_headers": header_pairs,
        "items": raw_items,
    }


def _parse_tabular_sheets(sheets: dict, source_label: str = "tabular file"):
    invoice_frames, item_frames = [], []
    for sheet_name, df in sheets.items():
        if df is None or df.empty:
            continue
        df = df.dropna(how="all").dropna(axis=1, how="all")
        if df.empty:
            continue
        mapping = _map_columns(df.columns)
        if not mapping:
            best_df = None
            best_mapping = {}
            max_header_scan = min(5, len(df))
            for idx in range(max_header_scan):
                candidate_headers = [_cell_str(v) for v in df.iloc[idx].tolist()]
                if not any(candidate_headers):
                    continue
                if len({h for h in candidate_headers if h}) <= 1:
                    continue
                candidate_df = df.iloc[idx + 1 :].copy()
                if candidate_df.empty:
                    continue
                candidate_df.columns = candidate_headers
                candidate_df = candidate_df.dropna(how="all").dropna(axis=1, how="all")
                if candidate_df.empty:
                    continue
                candidate_mapping = _map_columns(candidate_df.columns)
                if len(candidate_mapping) > len(best_mapping):
                    best_df = candidate_df
                    best_mapping = candidate_mapping
            if best_df is not None and best_mapping:
                df = best_df
                mapping = best_mapping
        if not mapping:
            continue
        tagged = (df, mapping, sheet_name)
        if _dataframe_looks_like_items(mapping):
            item_frames.append(tagged)
        elif _dataframe_looks_like_invoices(mapping) or "supplier_name" in mapping:
            invoice_frames.append(tagged)
        elif "item_description" in mapping:
            item_frames.append(tagged)
        else:
            invoice_frames.append(tagged)

    results = []
    if invoice_frames:
        items_by_invoice = {}
        for items_df, items_map, _ in item_frames:
            for _, row in items_df.iterrows():
                inv_no = _cell_str(_row_get(row, items_map, "invoice_number", ""))
                desc = _cell_str(_row_get(row, items_map, "item_description", ""))
                if not desc:
                    continue
                items_by_invoice.setdefault(inv_no, []).append(
                    {
                        "description": desc,
                        "hsn_sac": _cell_str(_row_get(row, items_map, "hsn_sac", "")),
                        "quantity": to_float(_row_get(row, items_map, "quantity", 1), 1.0) or 1.0,
                        "unit": _cell_str(_row_get(row, items_map, "unit", "nos")) or "nos",
                        "unit_price": money(_row_get(row, items_map, "unit_price", 0)),
                        "line_amount": money(_row_get(row, items_map, "line_amount", 0)),
                    }
                )
        for inv_df, inv_map, _ in invoice_frames:
            for _, row in inv_df.iterrows():
                if not any(_cell_str(v) for v in row.tolist()):
                    continue
                inv_no = _cell_str(_row_get(row, inv_map, "invoice_number", ""))
                linked = None
                if items_by_invoice:
                    linked = items_by_invoice.get(inv_no, [])
                    if not linked and "" in items_by_invoice and len(invoice_frames) == 1:
                        linked = items_by_invoice.get("", [])
                    if not linked:
                        linked = None
                results.append(_raw_from_tabular_row(row, inv_map, linked, source_label))
    elif item_frames:
        grouped = {}
        for items_df, items_map, _ in item_frames:
            for _, row in items_df.iterrows():
                desc = _cell_str(_row_get(row, items_map, "item_description", ""))
                if not desc:
                    continue
                inv_no = _cell_str(_row_get(row, items_map, "invoice_number", "")) or "UNKNOWN"
                bundle = grouped.setdefault(inv_no, {"header": row, "map": items_map, "items": []})
                bundle["items"].append(
                    {
                        "description": desc,
                        "hsn_sac": _cell_str(_row_get(row, items_map, "hsn_sac", "")),
                        "quantity": to_float(_row_get(row, items_map, "quantity", 1), 1.0) or 1.0,
                        "unit": _cell_str(_row_get(row, items_map, "unit", "nos")) or "nos",
                        "unit_price": money(_row_get(row, items_map, "unit_price", 0)),
                        "line_amount": money(_row_get(row, items_map, "line_amount", 0)),
                    }
                )
        for inv_no, bundle in grouped.items():
            raw = _raw_from_tabular_row(
                bundle["header"], bundle["map"], bundle["items"], source_label
            )
            if not raw.get("invoice_number") and inv_no != "UNKNOWN":
                raw["invoice_number"] = inv_no
            if money(raw.get("total_amount", 0)) == 0:
                total = round(sum(i["line_amount"] for i in bundle["items"]), 2)
                raw["total_amount"] = total
                if money(raw.get("taxable_value", 0)) == 0:
                    raw["taxable_value"] = total
            results.append(raw)

    if not results:
        raise ValueError(
            "Could not detect invoice columns. "
            "Use headers like Supplier Name, Invoice Number, Taxable Value, etc."
        )
    return results


def parse_excel_tables(file_bytes: bytes, filename: str):
    suffix = Path(filename).suffix.lower()
    engine = "openpyxl" if suffix == ".xlsx" else None
    sheets = pd.read_excel(BytesIO(file_bytes), sheet_name=None, engine=engine, dtype=object)
    if not sheets:
        raise ValueError("Workbook has no sheets")
    return _parse_tabular_sheets(sheets, source_label="Excel spreadsheet")


def parse_csv_tables(file_bytes: bytes):
    last_error = None
    df = None
    for encoding in ("utf-8-sig", "utf-8", "latin-1"):
        try:
            df = pd.read_csv(BytesIO(file_bytes), dtype=object, encoding=encoding)
            break
        except Exception as exc:
            last_error = exc
    if df is None:
        raise ValueError(f"Could not read CSV ({last_error})")
    return _parse_tabular_sheets({"CSV": df}, source_label="CSV file")


def _build_openai_user_content(file_bytes: bytes, filename: str, suffix: str):
    b64 = base64.b64encode(file_bytes).decode("utf-8")
    content = [{"type": "text", "text": EXTRACTION_PROMPT}]
    if suffix in MIME_TYPE_MAP and suffix != ".pdf":
        mime = MIME_TYPE_MAP[suffix]
        content.append(
            {
                "type": "image_url",
                "image_url": {"url": f"data:{mime};base64,{b64}"},
            }
        )
    elif suffix == ".pdf":
        content.append(
            {
                "type": "file",
                "file": {
                    "filename": filename,
                    "file_data": f"data:application/pdf;base64,{b64}",
                },
            }
        )
    else:
        raise ValueError(f"Unsupported file format: {suffix}")
    return content


@st.cache_data(show_spinner=False)
def _call_openai_api(file_bytes: bytes, filename: str, suffix: str, key: str, model: str):
    """Returns a list of raw invoice dicts extracted by OpenAI."""
    client = OpenAI(api_key=key, timeout=90.0)
    user_content = _build_openai_user_content(file_bytes, filename, suffix)

    def _is_retryable(msg: str) -> bool:
        keys = ("429", "500", "503", "504", "timeout", "timed out", "rate limit", "overloaded")
        return any(k.lower() in msg.lower() for k in keys)

    errors = []
    for attempt in range(3):
        try:
            response = client.chat.completions.create(
                model=model,
                messages=[{"role": "user", "content": user_content}],
                response_format={"type": "json_object"},
            )
            text = (response.choices[0].message.content or "").strip()
            if not text:
                errors.append(f"{model}: empty response")
                continue
            invoices = _parse_model_json_text(text)
            if invoices:
                return invoices
            errors.append(f"{model}: no invoices found in response")
        except json.JSONDecodeError as e:
            errors.append(f"{model}: invalid JSON ({e})")
            continue
        except Exception as e:
            msg = str(e)
            errors.append(f"{model}: {msg[:250]}")
            if _is_retryable(msg):
                time.sleep(2 ** attempt)
                continue
            break
    raise RuntimeError("OpenAI failed:\n" + "\n".join(errors))


def extract_file(file_bytes: bytes, filename: str, key: str):
    suffix = Path(filename).suffix.lower()
    try:
        if suffix == ".json":
            raws = parse_json_file(file_bytes)
            for raw in raws:
                if isinstance(raw, dict) and "confidence" not in raw:
                    raw["confidence"] = 100
                    raw["confidence_reason"] = "Parsed from structured JSON"
        elif suffix in {".xlsx", ".xls"}:
            raws = parse_excel_tables(file_bytes, filename)
        elif suffix == ".csv":
            raws = parse_csv_tables(file_bytes)
        else:
            raws = _call_openai_api(file_bytes, filename, suffix, key, PRODUCTION_MODEL)
    except Exception as e:
        st.error(f"Error processing {filename}: {e}")
        return [], []

    summaries, items = [], []
    for raw in raws:
        summary, item_rows = normalize_invoice(raw, filename)
        summaries.append(summary)
        items.extend(item_rows)
    if not summaries:
        st.warning(f"No invoice data found in {filename}.")
    return summaries, items


def prepare_items(records):
    out = []
    for it in records:
        desc = s(it.get("Item Description"))
        amount = money(it.get("Line Amount (₹)"))
        if not desc or amount <= 0:
            continue
        qty = to_float(it.get("Quantity", 1), 1.0) or 1.0
        unit = normalize_unit(it.get("Unit"))
        rate = money(it.get("Unit Price (₹)"))
        if rate <= 0 or abs(rate * qty - amount) > 0.5:
            rate = round(amount / qty, 2)
        out.append({"desc": desc[:100], "qty": qty, "unit": unit, "rate": rate, "amount": amount, "hsn_sac": s(it.get("HSN/SAC") or it.get("hsn_sac"))})
    return out


def match_items(items_df, row: dict, file_row_count: int):
    if items_df is None or items_df.empty or "Source File" not in items_df.columns:
        return []
    df = items_df[items_df["Source File"].astype(str) == s(row.get("Source File"))]
    if "Invoice Number" in df.columns:
        matched = df[df["Invoice Number"].astype(str).str.strip() == s(row.get("Invoice Number"))]
        if len(matched) or file_row_count > 1:
            df = matched
    return prepare_items(df.to_dict("records"))


def compute_amounts(row: dict, items: list):
    cgst = money(row.get("CGST (₹)"))
    sgst = money(row.get("SGST (₹)"))
    igst = money(row.get("IGST (₹)"))
    taxable = money(row.get("Taxable Value (₹)"))
    items_sum = round(sum(i["amount"] for i in items), 2)
    base = items_sum if items else taxable
    tax_total = round(cgst + sgst + igst, 2)
    total = money(row.get("Invoice Total (₹)"))
    if total <= 0:
        total = round(base + tax_total, 2)
    round_off = round(total - base - tax_total, 2)
    return {
        "base": base, "cgst": cgst, "sgst": sgst, "igst": igst,
        "tax_total": tax_total, "total": total, "round_off": round_off,
        "items_sum": items_sum, "taxable": taxable,
    }


def validate_row(row: dict, items: list):
    errors, warnings = [], []
    vt = s(row.get("Voucher Type"))
    if vt not in VOUCHER_RULES:
        errors.append("Voucher type must be Purchase, Sales, Credit Note or Debit Note")
    if not s(row.get("Party Name")) or s(row.get("Party Name")) == "Unknown Party":
        errors.append("Party name is missing")
    if not s(row.get("Invoice Number")):
        errors.append("Invoice number is missing")
    inv_dt = parse_date(row.get("Invoice Date"))
    if inv_dt is None:
        errors.append("Invoice date is missing or not understood")
    else:
        fy_from, fy_to = parse_date(CFG.get("fy_from")), parse_date(CFG.get("fy_to"))
        if fy_from and inv_dt < fy_from:
            errors.append(f"Invoice date {inv_dt:%d-%m-%Y} is before your Tally books start ({fy_from:%d-%m-%Y})")
        if fy_to and inv_dt > fy_to:
            errors.append(f"Invoice date {inv_dt:%d-%m-%Y} is after your Tally books end ({fy_to:%d-%m-%Y})")

    a = compute_amounts(row, items)
    if a["total"] <= 0:
        errors.append("Invoice total is zero")
    elif abs(a["round_off"]) > MAX_ROUND_OFF:
        errors.append(
            f"Totals do not add up: items/taxable ₹{a['base']:.2f} + tax ₹{a['tax_total']:.2f} "
            f"≠ total ₹{a['total']:.2f} (difference ₹{a['round_off']:.2f})"
        )

    if items and abs(a["items_sum"] - a["taxable"]) > 1.0 and a["taxable"] > 0:
        warnings.append(f"Line items total ₹{a['items_sum']:.2f} differs from taxable value ₹{a['taxable']:.2f}")
    if a["igst"] > 0 and (a["cgst"] > 0 or a["sgst"] > 0):
        warnings.append("Both IGST and CGST/SGST are present")
    if abs(a["cgst"] - a["sgst"]) > 0.01:
        warnings.append("CGST and SGST amounts differ")
    gstin = s(row.get("Party GSTIN")).upper()
    if gstin and not GSTIN_RE.match(gstin):
        warnings.append("Party GSTIN format looks wrong")
    note = s(row.get("Detection Note")).lower()
    confidence_reason = s(row.get("Confidence Reason")).lower()
    is_tabular_import = "parsed from excel spreadsheet" in confidence_reason or "parsed from csv file" in confidence_reason
    if ("please verify" in note or "could not match" in note) and not is_tabular_import:
        warnings.append("Voucher type was guessed - please verify")
    return errors, warnings


def voucher_key(row: dict) -> str:
    return "|".join(
        [s(row.get("Voucher Type")), s(row.get("Party Name")).lower(), s(row.get("Invoice Number")), s(row.get("Invoice Date"))]
    )


SEEN_PATH = app_home() / "seen_invoices.json"
PARTY_MAP_PATH = app_home() / PARTY_MAP_FILENAME


def _load_seen() -> dict:
    try:
        data = json.loads(SEEN_PATH.read_text(encoding="utf-8"))
        return {"files": data.get("files", {}), "invoices": data.get("invoices", {})}
    except (OSError, json.JSONDecodeError, AttributeError):
        return {"files": {}, "invoices": {}}


def _save_seen(seen: dict) -> None:
    try:
        SEEN_PATH.write_text(json.dumps(seen, indent=2), encoding="utf-8")
    except OSError:
        pass


def _file_fingerprint(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


# ----------------------------------------------------------------------------
# Tally XML
# ----------------------------------------------------------------------------
def _envelope(report_name: str, company_xml: str, messages_xml: str) -> str:
    return f"""<ENVELOPE>
    <HEADER><TALLYREQUEST>Import Data</TALLYREQUEST></HEADER>
    <BODY>
        <IMPORTDATA>
            <REQUESTDESC>
                <REPORTNAME>{report_name}</REPORTNAME>
                <STATICVARIABLES>
                    <SVCURRENTCOMPANY>{company_xml}</SVCURRENTCOMPANY>
                </STATICVARIABLES>
            </REQUESTDESC>
            <REQUESTDATA>{messages_xml}</REQUESTDATA>
        </IMPORTDATA>
    </BODY>
</ENVELOPE>"""


def fy_bounds(date_value, cfg=None):
    if cfg:
        f, t_ = parse_date(cfg.get("fy_from")), parse_date(cfg.get("fy_to"))
        if f and t_:
            return f.strftime("%Y%m%d"), t_.strftime("%Y%m%d")
    dt = parse_date(date_value)
    if not dt:
        return None, None
    y = dt.year if dt.month >= 4 else dt.year - 1
    return f"{y}0401", f"{y + 1}0331"


def _standard_envelope(report_id: str, company_xml: str, messages_xml: str, fy_from=None, fy_to=None) -> str:
    """The documented  Import / Data / <report>  envelope, with the period set explicitly."""
    period = ""
    if fy_from and fy_to:
        period = f"<SVFROMDATE>{fy_from}</SVFROMDATE><SVTODATE>{fy_to}</SVTODATE>"
    return f"""<ENVELOPE>
    <HEADER>
        <VERSION>1</VERSION>
        <TALLYREQUEST>Import</TALLYREQUEST>
        <TYPE>Data</TYPE>
        <ID>{report_id}</ID>
    </HEADER>
    <BODY>
        <DESC>
            <STATICVARIABLES>
                <SVCURRENTCOMPANY>{company_xml}</SVCURRENTCOMPANY>{period}
            </STATICVARIABLES>
        </DESC>
        <DATA>{messages_xml}</DATA>
    </BODY>
</ENVELOPE>"""

def is_service_item(item: dict) -> bool:
    """True when the HSN/SAC code starts with 9 (a service, e.g. rent)."""
    code = s(item.get("hsn_sac")).strip()
    return code.startswith("9")

def generate_tally_xml(row: dict, items: list, cfg: dict, variant: int = 1):
    vt = s(row.get("Voucher Type")) or "Purchase"
    rule = VOUCHER_RULES[vt]
    party_dr = rule["party_dr"]

    # Tally sign convention:  Debit  -==> ISDEEMEDPOSITIVE=Yes and NEGATIVE amount
    #                        Credit -==> ISDEEMEDPOSITIVE=No  and POSITIVE amount
    acct_sign = 1 if party_dr else -1      
    party_pos = "Yes" if party_dr else "No"
    acct_pos = "No" if party_dr else "Yes"

    def amt(sign, value):
        return f"{sign * value:.2f}"

    party_name = xml_escape(row.get("Party Name"))
    party_gstin = xml_escape(row.get("Party GSTIN"))
    inv_no = xml_escape(row.get("Invoice Number"))
    inv_date = tally_date(row.get("Invoice Date"))
    company_xml = xml_escape(cfg["company"])
    vt_xml = xml_escape(vt)
    source_file = xml_escape(row.get("Source File"))

    a = compute_amounts(row, items)
    is_purchase_side = rule["account"] == "purchase"
    account_ledger = xml_escape(cfg["purchase_ledger"] if is_purchase_side else cfg["sales_ledger"])
    account_parent = "Purchase Accounts" if is_purchase_side else "Sales Accounts"
    tax_names = [xml_escape(n) for n in cfg["input" if rule["tax"] == "input" else "output"]]
    tax_values = [a["cgst"], a["sgst"], a["igst"]]
    round_ledger = xml_escape(cfg["round_off_ledger"])

    msg = '<TALLYMESSAGE xmlns:UDF="TallyUDF">{}</TALLYMESSAGE>'

    units = {"nos"} | {i["unit"] for i in items}
    masters = "".join(
        msg.format(f'<UNIT ACTION="Create" NAME="{xml_escape(u)}"><NAME>{xml_escape(u)}</NAME>'
                   f'<ISSIMPLEUNIT>Yes</ISSIMPLEUNIT></UNIT>')
        for u in sorted(units)
    )

    is_cash = party_name.lower() == "cash"
    if not is_cash:
        gstin_xml = f"<PARTYGSTIN>{party_gstin}</PARTYGSTIN>" if party_gstin else ""
        masters += msg.format(
            f'<LEDGER ACTION="Create" NAME="{party_name}"><NAME>{party_name}</NAME>'
            f'<PARENT>{rule["group"]}</PARENT><ISBILLWISEON>Yes</ISBILLWISEON>{gstin_xml}</LEDGER>'
        )

    masters += msg.format(
        f'<LEDGER ACTION="Create" NAME="{account_ledger}"><NAME>{account_ledger}</NAME>'
        f'<PARENT>{account_parent}</PARENT></LEDGER>'
    )

    for name, value in zip(tax_names, tax_values):
        if value > 0:
            masters += msg.format(
                f'<LEDGER ACTION="Create" NAME="{name}"><NAME>{name}</NAME>'
                f'<PARENT>Duties &amp; Taxes</PARENT><TAXTYPE>GST</TAXTYPE></LEDGER>'
            )

    if abs(a["round_off"]) >= 0.005:
        masters += msg.format(
            f'<LEDGER ACTION="Create" NAME="{round_ledger}"><NAME>{round_ledger}</NAME>'
            f'<PARENT>Indirect Expenses</PARENT></LEDGER>'
        )

    inventory_xml = ""
    for it in items:
        if is_service_item(it):  # NEW
            continue             # NEW: no stock item, no inventory line
        desc = xml_escape(it["desc"])
        unit = xml_escape(it["unit"])
        masters += msg.format(
            f'<STOCKITEM ACTION="Create" NAME="{desc}"><NAME>{desc}</NAME>'
            f'<BASEUNITS>{unit}</BASEUNITS></STOCKITEM>'
        )
        inventory_xml += f"""
                    <INVENTORYALLOCATIONS.LIST>
                        <STOCKITEMNAME>{desc}</STOCKITEMNAME>
                        <ISDEEMEDPOSITIVE>{acct_pos}</ISDEEMEDPOSITIVE>
                        <RATE>{it['rate']:.2f}/{unit}</RATE>
                        <AMOUNT>{amt(acct_sign, it['amount'])}</AMOUNT>
                        <ACTUALQTY>{fmt_qty(it['qty'])} {unit}</ACTUALQTY>
                        <BILLEDQTY>{fmt_qty(it['qty'])} {unit}</BILLEDQTY>
                    </INVENTORYALLOCATIONS.LIST>"""

    # ---------------- Voucher entries ----------------
    bill_alloc = ""
    if not is_cash:
        bill_alloc = f"""
                    <BILLALLOCATIONS.LIST>
                        <NAME>{inv_no}</NAME>
                        <BILLTYPE>New Ref</BILLTYPE>
                        <AMOUNT>{amt(-acct_sign, a['total'])}</AMOUNT>
                    </BILLALLOCATIONS.LIST>"""

    body = f"""
                <ALLLEDGERENTRIES.LIST>
                    <LEDGERNAME>{party_name}</LEDGERNAME>
                    <ISDEEMEDPOSITIVE>{party_pos}</ISDEEMEDPOSITIVE>
                    <ISPARTYLEDGER>Yes</ISPARTYLEDGER>
                    <AMOUNT>{amt(-acct_sign, a['total'])}</AMOUNT>{bill_alloc}
                </ALLLEDGERENTRIES.LIST>
                <ALLLEDGERENTRIES.LIST>
                    <LEDGERNAME>{account_ledger}</LEDGERNAME>
                    <ISDEEMEDPOSITIVE>{acct_pos}</ISDEEMEDPOSITIVE>
                    <AMOUNT>{amt(acct_sign, a['base'])}</AMOUNT>{inventory_xml}
                </ALLLEDGERENTRIES.LIST>"""

    for name, value in zip(tax_names, tax_values):
        if value > 0:
            body += f"""
                <ALLLEDGERENTRIES.LIST>
                    <LEDGERNAME>{name}</LEDGERNAME>
                    <ISDEEMEDPOSITIVE>{acct_pos}</ISDEEMEDPOSITIVE>
                    <AMOUNT>{amt(acct_sign, value)}</AMOUNT>
                </ALLLEDGERENTRIES.LIST>"""

    ro = a["round_off"]
    if abs(ro) >= 0.005:
        ro_pos = acct_pos if ro > 0 else party_pos
        body += f"""
                <ALLLEDGERENTRIES.LIST>
                    <LEDGERNAME>{round_ledger}</LEDGERNAME>
                    <ISDEEMEDPOSITIVE>{ro_pos}</ISDEEMEDPOSITIVE>
                    <AMOUNT>{amt(acct_sign, ro)}</AMOUNT>
                </ALLLEDGERENTRIES.LIST>"""

    objview_attr = ' OBJVIEW="Accounting Voucher View"' if variant < 3 else ""
    view_tags = (
        "<PERSISTEDVIEW>Accounting Voucher View</PERSISTEDVIEW>\n            <ISINVOICE>No</ISINVOICE>"
        if variant < 3 else ""
    )
    vnum_tag = f"<VOUCHERNUMBER>{inv_no}</VOUCHERNUMBER>" if variant == 1 else ""
    refdate_tag = f"<REFERENCEDATE>{inv_date}</REFERENCEDATE>" if variant < 3 else ""

    voucher_inner = msg.format(f"""
        <VOUCHER ACTION="Create"{objview_attr} VCHTYPE="{vt_xml}">
            <DATE>{inv_date}</DATE>
            {refdate_tag}
            <VOUCHERTYPENAME>{vt_xml}</VOUCHERTYPENAME>
            <REFERENCE>{inv_no}</REFERENCE>
            {vnum_tag}
            <PARTYLEDGERNAME>{party_name}</PARTYLEDGERNAME>
            {view_tags}
            <NARRATION>Imported by Bill AI Agent from {source_file}</NARRATION>{body}
        </VOUCHER>""")

    if variant == 1:
        voucher_xml = _envelope("Vouchers", company_xml, voucher_inner)
    else:
        fy_from, fy_to = fy_bounds(row.get("Invoice Date"), cfg)
        voucher_xml = _standard_envelope("Vouchers", company_xml, voucher_inner, fy_from, fy_to)

    return _envelope("All Masters", company_xml, masters), voucher_xml


def _post(server_url: str, xml: str):
    return requests.post(
        server_url,
        data=xml.encode("utf-8"),
        headers={"Content-Type": "application/xml"},
        timeout=25,
    )


def _tally_count(text: str, tag: str) -> int:
    m = re.search(rf"<{tag}>(\d+)</{tag}>", text)
    return int(m.group(1)) if m else 0


def tally_error_hint(text: str) -> str:
    low = text.lower()
    if "date" in low and any(w in low for w in ("missing", "range", "period", "financial", "invalid")):
        return (
            " | WHAT TO CHECK: (1) the invoice date must fall inside the company's financial year "
            "(in Tally: Alt+F3 > Alter Company, check 'Financial year beginning from' / 'Books beginning from'); "
            "(2) Tally must be sitting at the Gateway of Tally - close any open voucher, report or dialog; "
            "(3) this voucher may already exist (same number) - search the Day Book; "
            "(4) open the file tally.imp in your TallyPrime folder - it logs the exact reason for every rejected import."
        )
    if "ledger" in low and any(w in low for w in ("not found", "does not exist", "not exist")):
        return " | WHAT TO CHECK: a ledger name does not exist in Tally and could not be auto-created."
    if "do not match" in low or "total" in low:
        return " | WHAT TO CHECK: voucher debit and credit totals differ - fix the amounts in 'Review and edit'."
    if "duplicate" in low or "already exists" in low:
        return " | WHAT TO CHECK: a voucher with this number already exists in Tally."
    if "unit" in low or "stock item" in low:
        return " | WHAT TO CHECK: the stock item already exists in Tally with a different base unit."
    return ""


_DATA_ERROR_WORDS = ("ledger", "do not match", "total", "stock item", "unit")


def _read_voucher_response(text: str):
    """Returns (ok, detail)."""
    line_errors = [e.strip() for e in re.findall(r"<LINEERROR>(.*?)</LINEERROR>", text, re.DOTALL)]
    if line_errors or _tally_count(text, "ERRORS") > 0 or _tally_count(text, "EXCEPTIONS") > 0:
        return False, "; ".join(line_errors) if line_errors else text[:600]
    if _tally_count(text, "CREATED") > 0 or _tally_count(text, "ALTERED") > 0:
        return True, ""
    return False, f"Voucher not created. Tally response: {text[:600]}"


def push_to_tally(row: dict, items: list, cfg: dict):
    url = cfg["url"]
    try:
        masters_xml, _ = generate_tally_xml(row, items, cfg, 1)
        m_resp = _post(url, masters_xml)
        master_errors = [
            e.strip() for e in re.findall(r"<LINEERROR>(.*?)</LINEERROR>", m_resp.text, re.DOTALL)
            if "already exists" not in e.lower()
        ]
        extra = f" | Master errors: {'; '.join(master_errors)}" if master_errors else ""

        failures = []
        for variant in (1, 2, 3):
            _, voucher_xml = generate_tally_xml(row, items, cfg, variant)
            resp = _post(url, voucher_xml)
            if resp.status_code != 200:
                return False, f"Tally returned HTTP {resp.status_code}"
            ok, detail = _read_voucher_response(resp.text)
            if ok:
                note = "" if variant == 1 else f" (accepted using request format {variant})"
                return True, (
                    f"Pushed {row.get('Voucher Type')} #{row.get('Invoice Number')} "
                    f"({row.get('Party Name')}) to TallyPrime.{note}"
                )
            failures.append(f"format {variant}: {detail}")
            if any(w in detail.lower() for w in _DATA_ERROR_WORDS):
                break  # real data problem, other formats will not help

        first = failures[0].split(": ", 1)[1] if failures else ""
        return False, "Tally Error: " + " || ".join(failures) + extra + tally_error_hint(first)
    except Exception as e:
        return False, f"Connection failed. Is TallyPrime running on {url} with the company open? Error: {e}"


def test_tally_connection(cfg: dict):
    xml = """<ENVELOPE>
    <HEADER><VERSION>1</VERSION><TALLYREQUEST>Export</TALLYREQUEST><TYPE>Collection</TYPE><ID>CompanyList</ID></HEADER>
    <BODY><DESC>
        <STATICVARIABLES><SVEXPORTFORMAT>$$SysName:XML</SVEXPORTFORMAT></STATICVARIABLES>
        <TDL><TDLMESSAGE>
            <COLLECTION NAME="CompanyList"><TYPE>Company</TYPE><FETCH>Name</FETCH></COLLECTION>
        </TDLMESSAGE></TDL>
    </DESC></BODY>
</ENVELOPE>"""
    try:
        r = _post(cfg["url"], xml)
        if r.status_code != 200:
            return False, f"Tally answered with HTTP {r.status_code}"
        if cfg["company"].lower() in r.text.lower():
            return True, f"Connected. Company '{cfg['company']}' is open in Tally."
        return False, ("Connected to Tally, but the company name was not found. "
                       "Open that company in TallyPrime or fix the name in Setup.")
    except Exception as e:
        return False, f"Cannot reach Tally at {cfg['url']}: {e}"


def _party_group(voucher_type: str) -> str:
    rule = VOUCHER_RULES.get(s(voucher_type) or "Purchase") or VOUCHER_RULES["Purchase"]
    return rule["group"]


def _cancel_party_push() -> None:
    st.session_state.pop("party_push", None)
    st.session_state["party_push_cancelled"] = True


def begin_party_matching(todo: list) -> str:
    """Fetch Tally party ledgers once and decide which names still need confirmation."""
    tally_ok, tally_msg = test_tally_connection(CFG)
    if not tally_ok:
        return tally_msg
    try:
        index = fetch_party_index(CFG, _post)
    except Exception as exc:
        return f"Could not read party ledgers from Tally: {exc}"

    party_map = load_party_map(PARTY_MAP_PATH)
    grouped: dict[str, dict] = {}
    for rd, _items, _key in todo:
        extracted = s(rd.get("Party Name"))
        group = _party_group(rd.get("Voucher Type"))
        match_key = party_match_key(group, extracted)
        bucket = grouped.setdefault(
            match_key,
            {
                "extracted": extracted,
                "group": group,
                "gstin": "",
                "invoices": [],
            },
        )
        if not bucket["gstin"]:
            bucket["gstin"] = s(rd.get("Party GSTIN")).upper()
        invoice_label = s(rd.get("Invoice Number")) or s(rd.get("Source File"))
        if invoice_label:
            bucket["invoices"].append(invoice_label)

    queue = {}
    resolutions = {}
    pending = []
    for match_key, bucket in grouped.items():
        extracted = bucket["extracted"]
        if extracted.lower() == "cash":
            resolutions[match_key] = extracted
            continue
        classified = classify_party(
            extracted,
            bucket["gstin"],
            bucket["group"],
            index,
            party_map,
            names_match,
        )
        classified["invoices"] = bucket["invoices"]
        classified["gstin"] = bucket["gstin"]
        queue[match_key] = classified
        if classified["status"] == "exact":
            resolutions[match_key] = classified["chosen"]
        else:
            pending.append(match_key)

    st.session_state.party_push = {
        "todo": todo,
        "resolutions": resolutions,
        "pending": pending,
        "queue": queue,
        "index": index,
    }
    return ""


def _apply_party_choice(match_key: str, chosen_name: str) -> None:
    state = st.session_state.get("party_push") or {}
    item = (state.get("queue") or {}).get(match_key) or {}
    chosen = s(chosen_name)
    state.setdefault("resolutions", {})[match_key] = chosen
    state["pending"] = [key for key in state.get("pending", []) if key != match_key]
    remember_party_mapping(PARTY_MAP_PATH, item.get("group", ""), item.get("extracted", ""), chosen)
    st.session_state.party_push = state


@st.dialog("Match party ledger", width="large", on_dismiss=_cancel_party_push)
def party_match_dialog() -> None:
    state = st.session_state.get("party_push") or {}
    pending = state.get("pending") or []
    if not pending:
        return

    match_key = pending[0]
    item = state["queue"][match_key]
    remaining = len(pending)
    st.write(
        f"Invoice party **{item['extracted']}** was not found as an exact ledger name "
        f"under **{item['group']}**."
    )
    if item.get("invoices"):
        st.caption("Used on invoice(s): " + ", ".join(item["invoices"]))
    if item.get("reason") == "gstin":
        st.info(f"GSTIN matches existing ledger **{item['preselect']}**. Confirm or choose another ledger.")
    elif item.get("reason") == "remembered":
        st.info(f"Previously mapped to **{item['preselect']}**. Confirm or choose another ledger.")
    st.caption(f"{remaining} unmatched part{'y' if remaining == 1 else 'ies'} left.")

    search = st.text_input("Search existing ledgers", key=f"party_search_{match_key}")
    options = item.get("options") or []
    if search.strip():
        needle = search.strip().lower()
        options = [led for led in options if needle in led["name"].lower()]
    option_names = [led["name"] for led in options]
    default_name = item.get("preselect") if item.get("preselect") in option_names else (option_names[0] if option_names else "")
    selected = ""
    if option_names:
        selected = st.selectbox(
            "Existing ledgers from Tally",
            option_names,
            index=option_names.index(default_name) if default_name in option_names else 0,
            key=f"party_select_{match_key}_{search.strip().lower()}",
        )
    else:
        st.warning("No matching party ledger is available in this Tally group.")

    new_name = st.text_input(
        "Or create a new ledger",
        value=item["extracted"],
        key=f"party_create_{match_key}",
        help="Edit this if the invoice used a short or handwritten name.",
    )

    use_col, create_col, cancel_col = st.columns(3)
    with use_col:
        if st.button("Use selected ledger", type="primary", disabled=not selected, key=f"party_use_{match_key}"):
            _apply_party_choice(match_key, selected)
            st.rerun()
    with create_col:
        if st.button("Create new ledger", key=f"party_new_{match_key}"):
            chosen = s(new_name)
            if not chosen:
                st.error("Enter a ledger name to create.")
            else:
                existing = find_ledger(state["index"].get(item["group"], []), chosen)
                _apply_party_choice(match_key, existing["name"] if existing else chosen)
                st.rerun()
    with cancel_col:
        if st.button("Cancel push", key=f"party_cancel_{match_key}"):
            _cancel_party_push()
            st.rerun()


def execute_resolved_push(state: dict) -> None:
    push_log = st.session_state.setdefault("push_log", {})
    with st.spinner("Pushing vouchers to TallyPrime..."):
        for rd, items, key in state["todo"]:
            row = dict(rd)
            match_key = party_match_key(_party_group(row.get("Voucher Type")), s(row.get("Party Name")))
            chosen = state.get("resolutions", {}).get(match_key)
            if chosen:
                row["Party Name"] = chosen
            ok, message = push_to_tally(row, items, CFG)
            push_log[key] = {"ok": ok, "message": message}


def continue_party_matching() -> None:
    if st.session_state.pop("party_push_cancelled", False):
        st.info("Push cancelled. No vouchers were sent to Tally.")
    error = st.session_state.pop("party_push_error", "")
    if error:
        st.error(error)
    state = st.session_state.get("party_push")
    if not state:
        return
    if state.get("pending"):
        st.info("Match each unmatched party to an existing Tally ledger, or create a new ledger.")
        party_match_dialog()
        return
    execute_resolved_push(state)
    st.session_state.pop("party_push", None)
    st.rerun()


def create_excel_workbook(summary_df: pd.DataFrame, items_df: pd.DataFrame):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="Invoice Summary", index=False)
        items_df.to_excel(writer, sheet_name="Line Items", index=False)

        for ws in writer.book.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
            header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            for col in ws.columns:
                max_len = max(len(str(cell.value or "")) for cell in col)
                ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(max_len + 3, 12), 60)

    output.seek(0)
    return output



ITEM_COLUMNS = [
    "Source File", "Invoice Number", "Item Description", "HSN/SAC",
    "Quantity", "Unit", "Unit Price (₹)", "Line Amount (₹)",
]

st.caption(
    "Upload invoices (PDF, image, JSON, Excel, or CSV). The app extracts data, "
    "suggests Purchase / Sales / Credit Note / Debit Note, then waits for human review. "
    "Nothing is sent to TallyPrime until you tick Reviewed and click Push to Tally."
)

uploaded_files = st.file_uploader(
    "Upload invoices (PDF, image, JSON, Excel, or CSV)",
    type=["pdf", "png", "jpg", "jpeg", "webp", "tif", "tiff", "json", "xlsx", "xls", "csv"],
    accept_multiple_files=True,
)

if not uploaded_files:
    st.session_state.pop("party_push", None)


def _status_of(errors, warnings, key, push_log, reviewed: bool):
    entry = push_log.get(key)
    if errors:
        return "Fix required"
    if entry and entry["ok"]:
        return "Pushed to Tally"
    if entry and not entry["ok"]:
        return "Push failed"
    if not reviewed:
        return "Awaiting review"
    if warnings:
        return "Reviewed — check warnings"
    return "Ready to push"


def _row_review_key(row: dict) -> str:
    return f"{s(row.get('Source File'))}|{s(row.get('Invoice Number'))}"


if uploaded_files:
    needs_api_key = any(not is_structured_file(f.name) for f in uploaded_files)
    if needs_api_key and not api_key:
        st.error(
            "OpenAI API Key is missing. Open Setup from the sidebar "
            "(required for PDF/image files). JSON, Excel, and CSV can be parsed without it."
        )
        st.stop()

    parsed_summaries, parsed_items = [], []
    blocked = []
    seen = _load_seen()
    batch_keys = set()
    progress = st.progress(0, text="Reading invoices...")
    for idx, uploaded in enumerate(uploaded_files):
        progress.progress(
            idx / len(uploaded_files),
            text=f"Extracting ({idx + 1}/{len(uploaded_files)}): {uploaded.name}...",
        )
        data = uploaded.getvalue()
        file_fp = _file_fingerprint(data)
        if file_fp in seen["files"]:
            blocked.append(f"{uploaded.name}: this exact file was already read")
            continue
        sums, itms = extract_file(data, uploaded.name, api_key)
        kept = []
        for srow in sums:
            ik = voucher_key(srow)
            if ik in seen["invoices"] or ik in batch_keys:
                blocked.append(
                    f"{uploaded.name}: invoice {s(srow.get('Invoice Number'))} "
                    f"({s(srow.get('Party Name'))}) was already read"
                )
                continue
            batch_keys.add(ik)
            kept.append(srow)
        if kept:
            parsed_summaries.extend(kept)
            parsed_items.extend(itms)
            seen["files"][file_fp] = {"name": uploaded.name}
            for srow in kept:
                seen["invoices"][voucher_key(srow)] = {"file": uploaded.name}
    progress.empty()
    _save_seen(seen)

    if blocked:
        st.error("Blocked as duplicates, not added:\n\n" + "\n".join(f"- {b}" for b in blocked))

    if not parsed_summaries:
        st.stop()

    st.success(f"Extracted {len(parsed_summaries)} document(s). Review each one before pushing to Tally.")

    push_log = st.session_state.setdefault("push_log", {})
    base_items_df = pd.DataFrame(parsed_items) if parsed_items else pd.DataFrame(columns=ITEM_COLUMNS)
    base_counts = pd.Series([r["Source File"] for r in parsed_summaries]).value_counts().to_dict()

    summary_df = pd.DataFrame(parsed_summaries)
    if "Confidence (%)" not in summary_df.columns:
        summary_df["Confidence (%)"] = 50
    if "Confidence Reason" not in summary_df.columns:
        summary_df["Confidence Reason"] = ""

    if "reviewed_map" not in st.session_state:
        st.session_state.reviewed_map = {}
    current_keys = {_row_review_key(r) for r in parsed_summaries}
    st.session_state.reviewed_map = {
        k: v for k, v in st.session_state.reviewed_map.items() if k in current_keys
    }

    flagged_rows = []
    for srow in parsed_summaries:
        items = match_items(base_items_df, srow, base_counts.get(srow["Source File"], 1))
        errors, warnings = validate_row(srow, items)
        conf = normalize_confidence(srow.get("Confidence (%)", 50))
        flagged_rows.append(bool(errors or warnings or conf <= confidence_threshold))

    summary_df["Needs Review"] = flagged_rows
    summary_df["Reviewed"] = [
        bool(st.session_state.reviewed_map.get(_row_review_key(r), False))
        for r in parsed_summaries
    ]

    low_count = int(
        (summary_df["Confidence (%)"].fillna(0).astype(float) <= confidence_threshold).sum()
    )
    flag_count = int(summary_df["Needs Review"].sum())
    st.info(
        "Human review is required for every invoice before Excel download or Push to Tally. "
        "Open the panel below, correct anything that looks wrong, then tick Reviewed on each row."
    )
    header_debug_cols = ["Source File", "Detected Headers", "Detected Mapping"]
    if all(col in summary_df.columns for col in header_debug_cols):
        header_debug_df = summary_df[header_debug_cols].copy()
        header_debug_df = header_debug_df[
            header_debug_df["Detected Headers"].astype(str).str.strip() != ""
        ].drop_duplicates(ignore_index=True)
        if not header_debug_df.empty:
            with st.expander("Detected source headers (debug)", expanded=False):
                st.dataframe(header_debug_df, hide_index=True)
    if flag_count:
        st.warning(
            f"{flag_count} invoice(s) have validation warnings, errors, or confidence "
            f"≤ {confidence_threshold}%. Check those first."
        )

    preferred_order = [
        "Source File", "Confidence (%)", "Needs Review", "Reviewed", "Confidence Reason",
        "Voucher Type", "Party Name", "Party GSTIN", "Invoice Number", "Invoice Date",
        "Taxable Value (₹)", "CGST (₹)", "SGST (₹)", "IGST (₹)", "Invoice Total (₹)",
        "Detection Note",
    ]
    ordered_cols = [c for c in preferred_order if c in summary_df.columns]
    ordered_cols += [c for c in summary_df.columns if c not in ordered_cols]
    summary_df = summary_df[ordered_cols]

    with st.expander("Review and edit extracted data", expanded=True):
        st.subheader("Extracted Invoices")
        edited_summary = show_editor(
            summary_df,
            num_rows="dynamic",
            key="summary_editor",
            column_config={
                "Voucher Type": st.column_config.SelectboxColumn(
                    "Voucher Type", options=VOUCHER_TYPES, required=True
                ),
                "Confidence (%)": st.column_config.NumberColumn(
                    "Confidence (%)", min_value=0, max_value=100, format="%d"
                ),
                "Needs Review": st.column_config.CheckboxColumn(
                    "Needs Review",
                    disabled=True,
                    help="Auto-flagged when confidence is low or validation found issues.",
                ),
                "Reviewed": st.column_config.CheckboxColumn(
                    "Reviewed",
                    help="Required on every invoice before Excel download or Push to Tally.",
                ),
                "Confidence Reason": st.column_config.TextColumn("Confidence Reason", width="medium"),
            },
        )
        for _, row in edited_summary.iterrows():
            st.session_state.reviewed_map[_row_review_key(row.to_dict())] = bool(
                row.get("Reviewed", False)
            )
        st.subheader("Extracted Line Items")
        edited_items = show_editor(base_items_df, num_rows="dynamic", key="items_editor")

    file_counts = edited_summary["Source File"].astype(str).value_counts().to_dict()
    ready_rows, check_rows = [], []
    for _, srow in edited_summary.iterrows():
        rd = srow.to_dict()
        items = match_items(edited_items, rd, file_counts.get(s(rd.get("Source File")), 1))
        errors, warnings = validate_row(rd, items)
        key = voucher_key(rd)
        reviewed = bool(rd.get("Reviewed", False))
        status = _status_of(errors, warnings, key, push_log, reviewed)
        entry = push_log.get(key)
        issues = errors + warnings
        if entry:
            issues = [entry["message"]] + issues
        conf = normalize_confidence(rd.get("Confidence (%)", 50))
        if not reviewed:
            issues = ["Human review required — tick Reviewed after checking"] + issues
        elif conf <= confidence_threshold:
            issues = [f"Low confidence (≤ {confidence_threshold}%) — confirm carefully"] + issues
        if not errors and reviewed:
            ready_rows.append((rd, items, key))
        check_rows.append(
            {
                "Source File": s(rd.get("Source File")),
                "Invoice": s(rd.get("Invoice Number")),
                "Party": s(rd.get("Party Name")),
                "Voucher Type": s(rd.get("Voucher Type")),
                "Confidence (%)": conf,
                "Total (₹)": money(rd.get("Invoice Total (₹)")),
                "Reviewed": reviewed,
                "Status": status,
                "Details": " | ".join(issues),
            }
        )

    st.subheader("Result")
    st.dataframe(pd.DataFrame(check_rows), hide_index=True)

    reviewed_mask = edited_summary.get(
        "Reviewed", pd.Series([False] * len(edited_summary))
    ).fillna(False).astype(bool)
    pending_review = ~reviewed_mask
    pending_review_count = int(pending_review.sum())
    export_summary = edited_summary.drop(
        columns=["Needs Review", "Reviewed"], errors="ignore"
    )

    col1, col2, col3 = st.columns([1, 1, 1])
    with col1:
        if pending_review_count:
            pending_counts = (
                edited_summary.loc[pending_review, "Source File"].astype(str).value_counts().to_dict()
            )
            pending_files = [f"{name} ({count})" for name, count in pending_counts.items()]
            st.error(
                "Human review required before Excel download or Push to Tally. "
                f"Still pending ({pending_review_count}): " + ", ".join(pending_files)
            )
            st.download_button(
                label="Download Excel Report",
                data=b"",
                file_name="bills_summary.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                disabled=True,
            )
        else:
            if low_count:
                st.info("All invoices reviewed, including low-confidence ones.")
            else:
                st.info("All invoices reviewed.")
            excel_data = create_excel_workbook(export_summary, edited_items)
            st.download_button(
                label="Download Excel Report",
                data=excel_data.getvalue(),
                file_name="bills_summary.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
    with col2:
        allow_repush = st.checkbox("Allow re-pushing vouchers already pushed", value=False)
    with col3:
        push_clicked = st.button(
            "Push to Tally",
            type="primary",
            disabled=pending_review_count > 0,
            help="Disabled until every invoice is marked Reviewed.",
        )

    if push_clicked:
        if pending_review_count:
            st.error("Tick Reviewed on every invoice before pushing to Tally.")
        else:
            todo = [
                (rd, it, k)
                for rd, it, k in ready_rows
                if allow_repush or not (push_log.get(k) or {}).get("ok")
            ]
            if not todo:
                st.warning(
                    "Nothing to push: every reviewed row is already pushed, or still has errors."
                )
            else:
                match_error = begin_party_matching(todo)
                if match_error:
                    st.session_state.pop("party_push", None)
                    st.session_state["party_push_error"] = match_error

    continue_party_matching()
