
import hashlib
import html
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
from google import genai
from google.genai import types
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


st.set_page_config(page_title="Purchase Bill Agent", layout="wide")
st.title("Purchase Bill AI Agent")

_DEFAULT_MODELS = [
    "gemini-3.5-flash",
    "gemini-3.5-flash-lite",
    "gemini-3.1-flash-lite",
    "gemini-3.1-pro-preview",
]
_env_models = os.getenv("GEMINI_MODELS", "")
try:
    if not _env_models:
        _env_models = st.secrets.get("GEMINI_MODELS", "")
except Exception:
    pass
MODELS_TO_TRY = [m.strip() for m in str(_env_models).split(",") if m.strip()] or _DEFAULT_MODELS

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


def _get_setting(name: str, default: str = "") -> str:
    """Read a setting from environment variables, then Streamlit secrets."""
    val = os.getenv(name, "")
    if not val:
        try:
            val = st.secrets.get(name, "")
        except Exception:
            val = ""
    return str(val or default)



api_key = os.getenv("GEMINI_API_KEY", "")
if not api_key:
    try:
        api_key = st.secrets["GEMINI_API_KEY"]
    except Exception:
        pass

LAST_MASTERS = [""]
STATE_FILE = Path(__file__).with_name("review_state.json")
ITEM_COLUMNS = [
    "Source File", "Invoice Number", "Item Description", "HSN/SAC",
    "Quantity", "Unit", "Unit Price (₹)", "Line Amount (₹)",
]
STATES = dict(x.split(":") for x in (
    "01:Jammu & Kashmir|02:Himachal Pradesh|03:Punjab|04:Chandigarh|05:Uttarakhand|06:Haryana|07:Delhi|"
    "08:Rajasthan|09:Uttar Pradesh|10:Bihar|11:Sikkim|12:Arunachal Pradesh|13:Nagaland|14:Manipur|15:Mizoram|"
    "16:Tripura|17:Meghalaya|18:Assam|19:West Bengal|20:Jharkhand|21:Odisha|22:Chhattisgarh|23:Madhya Pradesh|"
    "24:Gujarat|26:Dadra & Nagar Haveli and Daman & Diu|27:Maharashtra|29:Karnataka|30:Goa|31:Lakshadweep|"
    "32:Kerala|33:Tamil Nadu|34:Puducherry|35:Andaman & Nicobar Islands|36:Telangana|37:Andhra Pradesh|38:Ladakh"
).split("|"))


def load_state():
    empty = {"summaries": [], "items": [], "hashes": {}, "log": {}, "choices": {}, "rates": {}}
    try:
        return {**empty, **json.loads(STATE_FILE.read_text(encoding="utf-8"))}
    except (OSError, ValueError):
        return empty


def save_state(state):
    tmp = STATE_FILE.with_suffix(".tmp")
    tmp.write_text(json.dumps(state), encoding="utf-8")
    os.replace(tmp, STATE_FILE)


def _tag(block, name):
    m = re.search(rf"<{name}\b[^>]*>(.*?)</{name}>", block, re.S)
    return html.unescape(m.group(1)).strip() if m else ""


def get_ledgers(cfg):
    xml = f"""<ENVELOPE><HEADER><VERSION>1</VERSION><TALLYREQUEST>Export</TALLYREQUEST>
<TYPE>Collection</TYPE><ID>AgentLedgers</ID></HEADER><BODY><DESC><STATICVARIABLES>
<SVEXPORTFORMAT>$$SysName:XML</SVEXPORTFORMAT><SVCURRENTCOMPANY>{xml_escape(cfg['company'])}</SVCURRENTCOMPANY>
</STATICVARIABLES><TDL><TDLMESSAGE><COLLECTION NAME="AgentLedgers"><TYPE>Ledger</TYPE>
<FETCH>Name, Description, Notes, PartyGSTIN, GSTIN</FETCH></COLLECTION></TDLMESSAGE></TDL></DESC></BODY></ENVELOPE>"""
    try:
        text = _post(cfg["url"], xml).text
    except requests.RequestException:
        return {}
    found = re.findall(r'<LEDGER NAME="([^"]*)"[^>]*>(.*?)</LEDGER>', text, re.S)
    return {
        html.unescape(n).lower(): {
            "name": html.unescape(n),
            "text": _tag(b, "DESCRIPTION") + " " + _tag(b, "NOTES"),
            "gstin": (_tag(b, "PARTYGSTIN") or _tag(b, "GSTIN")).replace(" ", "").upper(),
        }
        for n, b in found
    }


def set_party_gstin(row, cfg):
    """Writes the GSTIN to the party ledger, trying several Tally formats and re-reading it each time."""
    raw_name = s(row.get("Party Name"))
    name, g = xml_escape(raw_name), xml_escape(s(row.get("Party GSTIN")).upper())
    place = xml_escape(STATES.get(g[:2], ""))
    start = fy_bounds(row.get("Invoice Date"), cfg)[0] or "20260401"
    comp = xml_escape(cfg["company"])
    reg = f"<APPLICABLEFROM>{start}</APPLICABLEFROM><GSTREGISTRATIONTYPE>Regular</GSTREGISTRATIONTYPE>"
    bodies = [
        f"<PARTYGSTIN>{g}</PARTYGSTIN><GSTREGISTRATIONTYPE>Regular</GSTREGISTRATIONTYPE>",
        f"<PARTYGSTIN>{g}</PARTYGSTIN>",
        f"<PARTYGSTIN>{g}</PARTYGSTIN><LEDGSTREGDETAILS.LIST>{reg}<GSTIN>{g}</GSTIN></LEDGSTREGDETAILS.LIST>",
        f"<LEDGSTREGDETAILS.LIST>{reg}<PLACEOFSUPPLY>{place}</PLACEOFSUPPLY><GSTIN>{g}</GSTIN></LEDGSTREGDETAILS.LIST>",
    ]
    problems = []
    for body in bodies:
        led = (f'<TALLYMESSAGE xmlns:UDF="TallyUDF"><LEDGER NAME="{name}" ACTION="Alter">'
               f"<NAME>{name}</NAME>{body}</LEDGER></TALLYMESSAGE>")
        for env in (_envelope("All Masters", comp, led), _standard_envelope("All Masters", comp, led)):
            try:
                text = _post(cfg["url"], env).text
            except requests.RequestException as e:
                return False, str(e)
            problems += re.findall(r"<LINEERROR>(.*?)</LINEERROR>", text, re.S)
            got = get_ledgers(cfg).get(raw_name.lower())
            if got and got["gstin"]:
                return True, ""
    return False, "; ".join(dict.fromkeys(p_.strip() for p_ in problems))[:300]


def snap_rate(x):
    for r in (0.25, 1.5, 2.5, 3, 5, 6, 9, 12, 14, 18, 28):
        if abs(x - r) <= 0.1:
            return r
    return round(x, 2)


def tally_versions(row, items, ledgers, saved=None):
    """Builds the 'Tally rate' version and the 'Invoice tax' version of a bill."""
    out = {"error": "", "tally": None, "invoice": None, "conflict": ""}
    party = ledgers.get(s(row.get("Party Name")).lower())
    if not party:
        out["error"] = "Party ledger not found in Tally - create it first"
        return out
    rates = {k.upper(): float(v) for k, v in re.findall(r"(CGST|SGST|IGST)\s*=\s*(\d+(?:\.\d+)?)", party["text"], re.I)}
    rates = rates or (saved or {}).get(party["name"].lower(), {})
    a = compute_amounts(row, items)
    base = a["base"]
    inv = {"CGST": a["cgst"], "SGST": a["sgst"], "IGST": a["igst"]}
    if inv["IGST"] > 0 and not (inv["CGST"] or inv["SGST"]):
        needed = ["IGST"]
    elif inv["CGST"] > 0 or inv["SGST"] > 0:
        needed = ["CGST", "SGST"]
    else:
        needed = ["IGST"] if "IGST" in rates and "CGST" not in rates else ["CGST", "SGST"]
    side = "Input" if VOUCHER_RULES.get(s(row.get("Voucher Type")), {}).get("tax") == "input" else "Output"

    def ledger_for(t, rate):
        found = ledgers.get(f"{t} {side} {rate:g}%".lower())
        return found["name"] if found else None

    inv_gstin = re.sub(r"\s", "", s(row.get("Party GSTIN"))).upper()
    final_gstin = party["gstin"] or (inv_gstin if GSTIN_RE.match(inv_gstin) else "")
    base_row = {**row, "Party Name": party["name"], "Party GSTIN": final_gstin,
                "_gstin_blank": bool(final_gstin and not party["gstin"])}

    t_row = {**base_row, "CGST (₹)": 0.0, "SGST (₹)": 0.0, "IGST (₹)": 0.0}
    names = {}
    used = {}
    for t in needed:
        if t in rates:
            used[t] = rates[t]
        elif inv[t] > 0 and base > 0:
            used[t] = snap_rate(inv[t] / base * 100)
        else:
            out["error"] = f"No {t} rate known for this party and the invoice has no {t} tax"
            return out
        n = ledger_for(t, used[t])
        if not n:
            out["error"] = f"Create tax ledger '{t} {side} {used[t]:g}%' in Tally"
            return out
        names[t] = n
        t_row[f"{t} (₹)"] = round(base * used[t] / 100 + 1e-9, 2)
    t_row["_rates"] = used
    t_row["_tax_ledgers"] = [names.get(t, f"{t} {side}") for t in ("CGST", "SGST", "IGST")]
    t_row["Invoice Total (₹)"] = round(base + t_row["CGST (₹)"] + t_row["SGST (₹)"] + t_row["IGST (₹)"], 2)

    i_row = {**base_row, "_rates": {t: snap_rate(inv[t] / base * 100) for t in inv if inv[t] > 0 and base > 0}}
    i_row["_tax_ledgers"] = [
        (ledger_for(t, round(inv[t] / base * 100, 2)) if inv[t] > 0 and base > 0 else None) or names.get(t) or f"{t} {side}"
        for t in ("CGST", "SGST", "IGST")
    ]
    tally_tax = t_row["CGST (₹)"] + t_row["SGST (₹)"] + t_row["IGST (₹)"]
    if any(abs(t_row[f"{t} (₹)"] - inv[t]) > 1 for t in inv):
        out["conflict"] = (f"Tally rate gives tax ₹{tally_tax:.2f} (bill total ₹{t_row['Invoice Total (₹)']:.2f}); "
                           f"invoice shows tax ₹{sum(inv.values()):.2f} (bill total ₹{money(row.get('Invoice Total (₹)')):.2f}).")
    out["tally"], out["invoice"] = t_row, i_row
    return out


def test_tally_connection(cfg):
    try:
        resp = _post(cfg["url"], "<ENVELOPE><HEADER><TALLYREQUEST>Export</TALLYREQUEST></HEADER></ENVELOPE>")
        if resp.status_code == 200:
            return True, "Connected"
        return False, f"Tally returned HTTP {resp.status_code}"
    except requests.RequestException as e:
        return False, f"Cannot reach Tally at {cfg['url']}: {e}"


def push_to_tally(row, items, cfg):
    masters_xml, voucher_xml = generate_tally_xml(row, items, cfg, variant=1)
    try:
        m_resp = _post(cfg["url"], masters_xml)
        LAST_MASTERS[0] = m_resp.text
        v_resp = _post(cfg["url"], voucher_xml)
    except requests.RequestException as e:
        return False, str(e)
    body = v_resp.text or ""
    created = _tally_count(body, "CREATED")
    errors = re.findall(r"<LINEERROR>(.*?)</LINEERROR>", body, re.S)
    if errors:
        err_text = "; ".join(dict.fromkeys(html.unescape(x).strip() for x in errors))
        return False, err_text + tally_error_hint(err_text)
    if created > 0 or "CREATED" not in body.upper():
        return True, "Imported into Tally."
    return False, "Tally did not create the voucher." + tally_error_hint(body)


def _status_of(errors, warnings, key, push_log):
    entry = push_log.get(key)
    if entry and entry.get("ok"):
        return "Pushed"
    if errors:
        return "Error"
    if entry:
        return "Failed"
    if warnings:
        return "Warning"
    return "Ready"


def create_excel_workbook(summary_df, items_df):
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="Summary", index=False)
        items_df.to_excel(writer, sheet_name="Line Items", index=False)
        for sheet_name in writer.sheets:
            ws = writer.sheets[sheet_name]
            hdr_fill = PatternFill("solid", fgColor="1F4E78")
            hdr_font = Font(color="FFFFFF", bold=True)
            for cell in ws[1]:
                cell.fill = hdr_fill
                cell.font = hdr_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            for col in ws.columns:
                col_letter = get_column_letter(col[0].column)
                max_len = max((len(str(c.value or "")) for c in col), default=10)
                ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 45)
    buf.seek(0)
    return buf


with st.sidebar:
    st.header("Configuration")
    if not api_key:
        api_key = st.text_input(
            "Gemini API Key",
            type="password",
            help="Enter your API key if not configured in secrets.",
        )
    else:
        st.success("API Key loaded")

    tally_company = st.text_input("Tally Company Name", value="Enterprise-Infotech")
    tally_url = st.text_input("Tally Server URL", value="http://localhost:9000")

    if st.button("Clear Cache & Reset"):
        save_state({})
        st.session_state.clear()
        st.cache_data.clear()
        st.rerun()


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


def xml_escape(text) -> str:
    return (
        str(text or "")
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
        .replace("'", "&apos;")
        .strip()
    )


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
        "Detection Note": note,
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


def _parse_gemini_text(text: str):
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
- Do not invent data. Use "" for unknown text and 0.0 for unknown numbers.
"""


@st.cache_data(show_spinner=False)
def _call_gemini_api(file_bytes: bytes, suffix: str, key: str):
    """Returns a list of raw invoice dicts extracted by Gemini."""
    client = genai.Client(api_key=key, http_options=types.HttpOptions(timeout=90000))

    mime = MIME_TYPE_MAP.get(suffix)
    if not mime:
        raise ValueError(f"Unsupported file format: {suffix}")
    file_part = types.Part.from_bytes(data=file_bytes, mime_type=mime)

    def _is_retryable(msg: str) -> bool:
        keys = ("429", "500", "503", "504", "UNAVAILABLE", "RESOURCE_EXHAUSTED", "DEADLINE", "timed out", "timeout")
        return any(k.lower() in msg.lower() for k in keys)

    errors = []
    for model_name in MODELS_TO_TRY:
        use_thinking = True
        for attempt in range(3):
            try:
                cfg = dict(response_mime_type="application/json", max_output_tokens=16384)
                if use_thinking:
                    cfg["thinking_config"] = types.ThinkingConfig(thinking_level="low")

                response = client.models.generate_content(
                    model=model_name,
                    contents=[file_part, EXTRACTION_PROMPT],
                    config=types.GenerateContentConfig(**cfg),
                )
                text = (response.text or "").strip() if response else ""
                if not text:
                    errors.append(f"{model_name}: empty response")
                    continue

                invoices = _parse_gemini_text(text)
                if invoices:
                    return invoices
                errors.append(f"{model_name}: no invoices found in response")
            except json.JSONDecodeError as e:
                errors.append(f"{model_name}: invalid JSON ({e})")
                continue
            except Exception as e:
                msg = str(e)
                errors.append(f"{model_name}: {msg[:250]}")
                if use_thinking and "thinking" in msg.lower():
                    use_thinking = False  # model/SDK rejects it: retry without
                    continue
                if _is_retryable(msg):
                    time.sleep(2 ** attempt)
                    continue
                break

    raise RuntimeError("Gemini failed:\n" + "\n".join(errors))


def extract_file(file_bytes: bytes, filename: str, key: str):
    suffix = Path(filename).suffix.lower()
    try:
        raws = parse_json_file(file_bytes) if suffix == ".json" else _call_gemini_api(file_bytes, suffix, key)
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
        out.append({"desc": desc[:100], "qty": qty, "unit": unit, "rate": rate, "amount": amount})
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
    if "⚠" in s(row.get("Detection Note")):
        warnings.append("Voucher type was guessed - please verify")
    return errors, warnings


def voucher_key(row: dict) -> str:
    return "|".join(
        [s(row.get("Voucher Type")), s(row.get("Party Name")).lower(), s(row.get("Invoice Number")), s(row.get("Invoice Date"))]
    )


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
    gstin = s(row.get("Party GSTIN")).upper()
    state = xml_escape(STATES.get(gstin[:2], ""))
    gst_voucher = ""
    if gstin and variant < 3:
        intra = a["cgst"] > 0 or a["sgst"] > 0
        place = state if (rule["account"] == "sales" or intra) else ""
        gst_voucher = (
            f"<PARTYNAME>{party_name}</PARTYNAME><PARTYMAILINGNAME>{party_name}</PARTYMAILINGNAME>"
            f"<BASICBUYERNAME>{party_name}</BASICBUYERNAME>"
            f"<PARTYGSTIN>{party_gstin}</PARTYGSTIN><GSTREGISTRATIONTYPE>Regular</GSTREGISTRATIONTYPE>"
            + (f"<STATENAME>{state}</STATENAME><COUNTRYOFRESIDENCE>India</COUNTRYOFRESIDENCE>" if state else "")
            + (f"<PLACEOFSUPPLY>{place}</PLACEOFSUPPLY>" if place else "")
        )
    if row.get("_gstin_blank") and gstin and not is_cash:
        masters += msg.format(
            f'<LEDGER ACTION="Alter" NAME="{party_name}"><NAME>{party_name}</NAME>'
            f'<PARTYGSTIN>{party_gstin}</PARTYGSTIN><GSTREGISTRATIONTYPE>Regular</GSTREGISTRATIONTYPE></LEDGER>'
        )

    masters += msg.format(
        f'<LEDGER ACTION="Create" NAME="{account_ledger}"><NAME>{account_ledger}</NAME>'
        f'<PARENT>{account_parent}</PARENT></LEDGER>'
    )

    if abs(a["round_off"]) >= 0.005:
        masters += msg.format(
            f'<LEDGER ACTION="Create" NAME="{round_ledger}"><NAME>{round_ledger}</NAME>'
            f'<PARENT>Indirect Expenses</PARENT></LEDGER>'
        )

    inventory_xml = ""
    for it in items:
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
            <PARTYLEDGERNAME>{party_name}</PARTYLEDGERNAME>{gst_voucher}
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
                       "Open that company in TallyPrime or fix the name in the sidebar.")
    except Exception as e:
        return False, f"Cannot reach Tally at {cfg['url']}: {e}"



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
    "Upload your invoices. The app reads them, decides Purchase / Sales / Credit Note / Debit Note, "
    "checks the numbers and posts them to TallyPrime."
)

uploaded_files = st.file_uploader(
    "Upload bills (PDF, JSON, JPG, PNG, WEBP, TIFF)",
    type=["pdf", "json", "jpg", "jpeg", "png", "webp", "tif", "tiff"],
    accept_multiple_files=True,
    key="bill_uploader",
)

ss = st.session_state
if "state" not in ss:
    ss.state = load_state()
    ss.base_s, ss.base_i, ss.ver = ss.state["summaries"], ss.state["items"], 0
state = ss.state
push_log = state["log"]

_done = {k for k, v_ in push_log.items() if v_.get("ok")}
_gone = [x for x in state["summaries"] if voucher_key(x) in _done]
if _gone:
    _pairs = {(s(x.get("Source File")), s(x.get("Invoice Number"))) for x in _gone}
    state["summaries"] = [x for x in state["summaries"] if voucher_key(x) not in _done]
    state["items"] = [x for x in state["items"] if (s(x.get("Source File")), s(x.get("Invoice Number"))) not in _pairs]
    save_state(state)
    ss.base_s, ss.base_i = state["summaries"], state["items"]
    ss.ver += 1

new_files = [(f, hashlib.sha256(f.getvalue()).hexdigest()) for f in uploaded_files or []]
new_files = [(f, h) for f, h in new_files if state["hashes"].get(f.name) != h and h not in ss.get("skip", set())]
if new_files:
    if not api_key and any(not f.name.lower().endswith(".json") for f, _ in new_files):
        st.error("Please enter your Gemini API Key.")
        st.stop()
    added = False
    for f, h in new_files:
        with st.spinner(f"Reading {f.name}..."):
            sums, itms = extract_file(f.getvalue(), f.name, api_key)
        if not sums:
            continue
        for x in sums:
            push_log.pop(voucher_key(x), None)
        state["summaries"] = [r for r in state["summaries"] if r.get("Source File") != f.name] + [{"Reviewed": False, **r} for r in sums]
        state["items"] = [r for r in state["items"] if r.get("Source File") != f.name] + itms
        state["hashes"][f.name] = h
        added = True
    if added:
        save_state(state)
        ss.base_s, ss.base_i = state["summaries"], state["items"]
        ss.ver += 1

flash = ss.pop("flash", None)
if flash:
    for ok, inv, party, msg in flash:
        st.toast(f"Invoice {inv} ({party}) " + ("pushed to Tally" if ok else "FAILED"), icon="✅" if ok else "❌")
    good = [f"{inv} ({party})" for ok, inv, party, _ in flash if ok]
    if good:
        st.success(f"Successfully pushed {len(good)} bill(s) to Tally: " + ", ".join(good))
    for ok, inv, party, msg in flash:
        if not ok:
            st.error(f"Invoice {inv} ({party}) was not pushed: {msg}")
        elif "WARNING" in msg:
            st.warning(f"Invoice {inv} ({party}): {msg}")
        else:
            st.info(f"Invoice {inv} ({party}): {msg}")

if not state["summaries"]:
    st.stop()

st.subheader("Extracted bill items")
edited_summary = show_editor(
    pd.DataFrame(ss.base_s), num_rows="dynamic", hide_index=True, key=f"sum_{ss.ver}",
    column_config={"Voucher Type": st.column_config.SelectboxColumn(options=VOUCHER_TYPES, required=True)},
)
st.subheader("Line items")
edited_items = show_editor(pd.DataFrame(ss.base_i, columns=ITEM_COLUMNS), num_rows="dynamic", key=f"item_{ss.ver}")
state["summaries"] = json.loads(edited_summary.to_json(orient="records"))
state["items"] = json.loads(edited_items.to_json(orient="records"))
save_state(state)

ledgers = get_ledgers(CFG)
if not ledgers:
    st.warning("Could not read ledgers from Tally. Your bills are saved; open Tally with the company loaded.")

counts = edited_summary["Source File"].astype(str).value_counts().to_dict()
reviewed, check_rows = [], []
for rd in state["summaries"]:
    items = match_items(edited_items, rd, counts.get(s(rd.get("Source File")), 1))
    key = voucher_key(rd)
    v = tally_versions(rd, items, ledgers, state["rates"])
    chosen = state["choices"].get(key)
    send = (v["invoice"] if chosen == "invoice" else v["tally"]) or rd
    errors, warnings = validate_row(send, items)
    if v["error"]:
        errors.append(v["error"])
    conflict = bool(v["conflict"]) and chosen is None
    if conflict:
        warnings.append(v["conflict"])
    if rd.get("Reviewed") is True and not errors:
        reviewed.append({"row": send, "items": items, "key": key, "v": v, "conflict": conflict})
    entry = push_log.get(key)
    check_rows.append({
        "Invoice": s(rd.get("Invoice Number")), "Party": s(rd.get("Party Name")),
        "Reviewed": rd.get("Reviewed") is True,
        "CGST": money(send.get("CGST (₹)")), "SGST": money(send.get("SGST (₹)")),
        "IGST": money(send.get("IGST (₹)")), "Total": money(send.get("Invoice Total (₹)")),
        "Tax from": "Invoice" if chosen == "invoice" else ("Ask at push" if conflict else "Tally"),
        "Status": _status_of(errors, warnings, key, push_log),
        "Details": " | ".join(errors + warnings + ([entry["message"]] if entry else [])),
    })

st.subheader("Result")
st.dataframe(pd.DataFrame(check_rows), hide_index=True)

pending = [r for r in reviewed if not (push_log.get(r["key"]) or {}).get("ok")]


def do_push(rows):
    ok, msg = test_tally_connection(CFG)
    if not ok:
        st.error(msg)
        st.toast(msg, icon="❌")
        return
    results = []
    with st.status(f"Pushing {len(rows)} bill(s) to Tally...", expanded=True) as box:
        for i, r in enumerate(rows, 1):
            row = r["row"]
            st.write(f"{i}/{len(rows)}: Invoice {row.get('Invoice Number')} - {row.get('Party Name')}")
            ok, message = push_to_tally(row, r["items"], CFG)
            message = html.unescape(message)
            _g = s(row.get("Party GSTIN")).upper()
            if ok and GSTIN_RE.match(_g):
                fresh = get_ledgers(CFG).get(s(row.get("Party Name")).lower())
                if fresh and fresh["gstin"]:
                    message += f" GSTIN in Tally ledger: {fresh['gstin']}."
                else:
                    saved, why = set_party_gstin(row, CFG)
                    message += f" GSTIN {_g} saved in Tally." if saved else f" WARNING: GSTIN {_g} could not be confirmed in Tally. Tally said: " + (why or "no error text (see tally.imp)")
            elif ok:
                message += f" WARNING: GSTIN not written - the Party GSTIN cell is empty or invalid (value: '{_g}')."
            push_log[r["key"]] = {"ok": ok, "message": message}
            save_state(state)
            results.append((ok, row.get("Invoice Number"), row.get("Party Name"), message))
        box.update(label="Finished", state="complete")
    done = [r for r, res in zip(rows, results) if res[0]]
    for r in done:
        h_ = state["hashes"].pop(s(r["row"].get("Source File")), None)
        if h_:
            ss.setdefault("skip", set()).add(h_)
    for r in done:
        pk = s(r["row"].get("Party Name")).lower()
        for t_, rate in (r["row"].get("_rates") or {}).items():
            state["rates"].setdefault(pk, {}).setdefault(t_, rate)
    keys_done = {r["key"] for r in done}
    pairs = {(s(r["row"].get("Source File")), s(r["row"].get("Invoice Number"))) for r in done}
    state["summaries"] = [x for x in state["summaries"] if voucher_key(x) not in keys_done]
    state["items"] = [x for x in state["items"]
                      if (s(x.get("Source File")), s(x.get("Invoice Number"))) not in pairs]
    save_state(state)
    ss.base_s, ss.base_i = state["summaries"], state["items"]
    ss.ver += 1
    ss.flash = results
    st.rerun()


def conflict_ui(rows):
    st.write("The saved Tally tax rate for these parties differs from the invoice. Which should be posted?")
    picks, remember = {}, {}
    for r in rows:
        party = r["row"].get("Party Name")
        inv_no = r["row"].get("Invoice Number")
        st.markdown(f"**{party} - Invoice {inv_no}**")
        st.caption(r["v"]["conflict"])
        picks[r["key"]] = st.radio("Use", ["Tally rate", "Invoice tax"], key=f"pick_{r['key']}", horizontal=True, label_visibility="collapsed")
        remember[r["key"]] = st.checkbox("If Invoice tax: remember this rate for the party from now on", key=f"rem_{r['key']}")
    if st.button("Confirm and push", type="primary"):
        for k, choice in picks.items():
            state["choices"][k] = "tally" if choice == "Tally rate" else "invoice"
        for r in rows:
            if picks[r["key"]] == "Invoice tax" and remember[r["key"]]:
                state["rates"][s(r["v"]["tally"].get("Party Name")).lower()] = dict(r["v"]["invoice"]["_rates"])
        save_state(state)
        ss.go_push = ss.get("queued", list(picks))
        st.rerun()


_dlg = getattr(st, "dialog", None) or getattr(st, "experimental_dialog", None)
if _dlg:
    conflict_ui = _dlg("Tax rate differs from invoice")(conflict_ui)


def start_push(rows):
    ss.queued = [r["key"] for r in rows]
    if any(r["conflict"] for r in rows):
        ss.ask = True
        st.rerun()
    else:
        do_push(rows)


if ss.pop("ask", False):
    conflict_ui([r for r in reviewed if r["key"] in ss.get("queued", []) and r["conflict"]])
if ss.get("go_push"):
    keys = ss.pop("go_push")
    do_push([r for r in reviewed if r["key"] in keys])

pending_keys = sorted(r["key"] for r in pending)
if pending and ss.get("declined") != pending_keys:
    st.markdown(
        """
        <style>
        .st-key-push_prompt_box {
            background: rgba(28, 131, 225, 0.14);
            border: 1px solid rgba(28, 131, 225, 0.38);
            border-radius: 0.5rem;
            padding: 0.75rem 1rem;
        }
        .st-key-push_prompt_box [data-testid="stVerticalBlock"] {
            gap: 0.6rem;
        }
        .st-key-push_prompt_box [data-testid="stHorizontalBlock"] {
            justify-content: flex-start;
            align-items: center;
            gap: 0.55rem;
            flex-wrap: wrap;
        }
        .st-key-push_prompt_box [data-testid="stColumn"] {
            flex: 0 0 auto !important;
            width: auto !important;
            min-width: 0 !important;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )
    with st.container(key="push_prompt_box"):
        st.markdown(
            f"<div style='color:#6cb2ff;'>{len(pending)} of {len(check_rows)} bills are reviewed and ready. "
            f"Push them to Tally now?</div>",
            unsafe_allow_html=True,
        )
        yes_col, no_col = st.columns([0.01, 0.01])
        if yes_col.button("Yes", key="btn_push_yes"):
            start_push(pending)
        if no_col.button("No", key="btn_push_no"):
            ss.declined = pending_keys
            st.rerun()

st.download_button("Download Excel Report",
                   data=create_excel_workbook(edited_summary, edited_items).getvalue(),
                   file_name="bills_summary.xlsx")
allow_repush = st.checkbox("Allow re-pushing vouchers already pushed")
if st.button("Push to Tally", type="primary"):
    rows = reviewed if allow_repush else pending
    if rows:
        start_push(rows)
    else:
        st.warning("No reviewed, error-free bills to push.")
