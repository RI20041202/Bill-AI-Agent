import base64
import json
import os
from io import BytesIO
from pathlib import Path

import pandas as pd
import streamlit as st
from openai import OpenAI
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# Page Configuration
st.set_page_config(page_title="Purchase Bill AI Agent", layout="wide")
st.title("Purchase Bill AI Agent")
st.caption("Automated document extraction to excel")

# Load API Key from Environment or Streamlit Secrets automatically
api_key = os.getenv("OPENAI_API_KEY", "")

if not api_key:
    try:
        api_key = st.secrets["OPENAI_API_KEY"]
    except Exception:
        pass

with st.sidebar:
    st.header("Configuration")
    if not api_key:
        api_key = st.text_input(
            "OpenAI API Key",
            type="password",
            help="Enter your API key if not configured in secrets.",
        )
    else:
        st.success("API Key loaded automatically")

    confidence_threshold = st.slider(
        "Low confidence threshold",
        min_value=0,
        max_value=100,
        value=70,
        help="Invoices at or below this score must be reviewed before download.",
    )

PRODUCTION_MODEL = "gpt-6-luna"

EXTRACTION_PROMPT = """
Extract structured accounting details from this invoice image or document.
Return a valid JSON object matching this exact schema:
{
    "supplier_name": "Supplier or Vendor Name",
    "supplier_gstin": "15-digit GSTIN or empty string if not present",
    "invoice_number": "Invoice or Bill Number",
    "invoice_date": "YYYY-MM-DD or as appearing on invoice",
    "taxable_value": 0.0,
    "cgst": 0.0,
    "sgst": 0.0,
    "igst": 0.0,
    "total_tax": 0.0,
    "total_amount": 0.0,
    "confidence": 85,
    "confidence_reason": "Brief note on clarity/ambiguity of the extraction",
    "items": [
        {
            "description": "Item description",
            "hsn_sac": "HSN/SAC code",
            "quantity": 1.0,
            "unit_price": 0.0,
            "line_amount": 0.0
        }
    ]
}

Rules:
- Extract all numerical values accurately without currency symbols or commas.
- If CGST/SGST apply, extract them. If IGST applies, extract igst and leave cgst/sgst as 0.0.
- confidence must be an integer from 0 to 100 reflecting how sure you are about the extraction.
- Lower confidence when text is blurry, fields are missing, amounts don't reconcile, or GST type is unclear.
- confidence_reason should be a short human-readable explanation.
"""


# Helper to convert/clean money values safely
def money(value):
    if value is None:
        return 0.0
    cleaned = (
        str(value)
        .replace(",", "")
        .replace("₹", "")
        .replace("INR", "")
        .strip()
    )
    try:
        return round(float(cleaned), 2)
    except ValueError:
        return 0.0


def normalize_confidence(value, default=50):
    try:
        score = float(value)
    except (TypeError, ValueError):
        return default
    return int(max(0, min(100, round(score))))


def with_review_fields(res: dict, confidence: int, reason: str = ""):
    res["Confidence (%)"] = confidence
    res["Confidence Reason"] = reason
    return res


def _norm_col(name) -> str:
    return (
        str(name)
        .strip()
        .lower()
        .replace("_", " ")
        .replace("-", " ")
        .replace("/", " ")
        .replace("₹", "")
        .replace("(", " ")
        .replace(")", " ")
        .replace(".", " ")
    )


def _collapse_spaces(text: str) -> str:
    return " ".join(text.split())


HEADER_ALIASES = {
    "supplier_name": [
        "supplier name",
        "supplier",
        "vendor",
        "vendor name",
        "party name",
        "party",
        "seller",
        "seller name",
    ],
    "supplier_gstin": [
        "supplier gstin",
        "gstin",
        "gst no",
        "gst number",
        "gstin uin",
        "vendor gstin",
    ],
    "invoice_number": [
        "invoice number",
        "invoice no",
        "invoice #",
        "inv no",
        "bill number",
        "bill no",
        "invoice",
    ],
    "invoice_date": [
        "invoice date",
        "bill date",
        "date",
        "inv date",
    ],
    "taxable_value": [
        "taxable value",
        "taxable amount",
        "taxable total",
        "taxable",
        "subtotal",
        "net amount",
    ],
    "cgst": ["cgst", "cgst amount"],
    "sgst": ["sgst", "sgst amount"],
    "igst": ["igst", "igst amount"],
    "total_amount": [
        "invoice total",
        "grand total",
        "total amount",
        "total",
        "amount",
        "net payable",
        "bill amount",
    ],
    "item_description": [
        "item description",
        "description",
        "item",
        "product",
        "particulars",
        "item name",
    ],
    "hsn_sac": ["hsn sac", "hsn", "sac", "hsn code"],
    "quantity": ["quantity", "qty", "qnty"],
    "unit_price": [
        "unit price",
        "rate",
        "price",
        "unit rate",
    ],
    "line_amount": [
        "line amount",
        "amount",
        "line total",
        "taxable amount",
        "value",
    ],
}


def _map_columns(columns) -> dict:
    """Map normalized dataframe columns to canonical field names."""
    normalized = {_collapse_spaces(_norm_col(c)): c for c in columns}
    mapping = {}
    for field, aliases in HEADER_ALIASES.items():
        for alias in aliases:
            key = _collapse_spaces(alias)
            if key in normalized:
                mapping[field] = normalized[key]
                break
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


def _build_invoice_from_row(
    row,
    mapping,
    filename: str,
    item_rows: list | None = None,
    reason: str = "Parsed from tabular file",
):
    supplier_name = _cell_str(_row_get(row, mapping, "supplier_name", "Unknown Supplier"))
    supplier_gstin = _cell_str(_row_get(row, mapping, "supplier_gstin", ""))
    invoice_number = _cell_str(_row_get(row, mapping, "invoice_number", ""))
    invoice_date = _cell_str(_row_get(row, mapping, "invoice_date", ""))
    taxable = money(_row_get(row, mapping, "taxable_value", 0))
    cgst = money(_row_get(row, mapping, "cgst", 0))
    sgst = money(_row_get(row, mapping, "sgst", 0))
    igst = money(_row_get(row, mapping, "igst", 0))
    total = money(
        _row_get(
            row,
            mapping,
            "total_amount",
            taxable + cgst + sgst + igst,
        )
    )

    if item_rows is None:
        item_rows = []
        desc = _cell_str(_row_get(row, mapping, "item_description", ""))
        if desc:
            item_rows.append(
                {
                    "Source File": filename,
                    "Item Description": desc,
                    "HSN/SAC": _cell_str(_row_get(row, mapping, "hsn_sac", "")),
                    "Quantity": float(
                        money(_row_get(row, mapping, "quantity", 1)) or 1
                    ),
                    "Unit Price (₹)": money(_row_get(row, mapping, "unit_price", 0)),
                    "Line Amount (₹)": money(_row_get(row, mapping, "line_amount", 0)),
                }
            )

    res = {
        "Source File": filename,
        "Supplier Name": supplier_name or "Unknown Supplier",
        "Supplier GSTIN": supplier_gstin,
        "Invoice Number": invoice_number,
        "Invoice Date": invoice_date,
        "Taxable Value (₹)": taxable,
        "Invoice Total (₹)": total,
        "_items": item_rows,
    }
    if igst > 0:
        res["IGST (₹)"] = igst
    else:
        if cgst > 0:
            res["CGST (₹)"] = cgst
        if sgst > 0:
            res["SGST (₹)"] = sgst
    return with_review_fields(res, confidence=95, reason=reason)


def _dataframe_looks_like_items(mapping: dict) -> bool:
    return "item_description" in mapping and "invoice_number" not in mapping


def _dataframe_looks_like_invoices(mapping: dict) -> bool:
    return any(
        field in mapping
        for field in (
            "invoice_number",
            "supplier_name",
            "total_amount",
            "taxable_value",
        )
    )


def _parse_tabular_sheets(
    sheets: dict, filename: str, source_label: str = "tabular file"
):
    """Shared parser for Excel/CSV tables → invoice result list."""
    results = []
    invoice_frames = []
    item_frames = []
    reason = f"Parsed from {source_label}"

    for sheet_name, df in sheets.items():
        if df is None or df.empty:
            continue
        df = df.dropna(how="all").dropna(axis=1, how="all")
        if df.empty:
            continue
        mapping = _map_columns(df.columns)
        if not mapping:
            continue
        tagged = (df, mapping, sheet_name)
        if _dataframe_looks_like_items(mapping):
            item_frames.append(tagged)
        elif _dataframe_looks_like_invoices(mapping):
            invoice_frames.append(tagged)
        elif "item_description" in mapping:
            item_frames.append(tagged)
        else:
            invoice_frames.append(tagged)

    # Case 1: explicit invoice rows (+ optional line-items sheet)
    if invoice_frames:
        items_by_invoice = {}
        for items_df, items_map, _ in item_frames:
            for _, row in items_df.iterrows():
                inv_no = _cell_str(
                    _row_get(row, items_map, "invoice_number", "")
                )
                desc = _cell_str(
                    _row_get(row, items_map, "item_description", "")
                )
                if not desc:
                    continue
                item = {
                    "Source File": filename,
                    "Item Description": desc,
                    "HSN/SAC": _cell_str(
                        _row_get(row, items_map, "hsn_sac", "")
                    ),
                    "Quantity": float(
                        money(_row_get(row, items_map, "quantity", 1)) or 1
                    ),
                    "Unit Price (₹)": money(
                        _row_get(row, items_map, "unit_price", 0)
                    ),
                    "Line Amount (₹)": money(
                        _row_get(row, items_map, "line_amount", 0)
                    ),
                }
                items_by_invoice.setdefault(inv_no, []).append(item)

        for inv_df, inv_map, _ in invoice_frames:
            for _, row in inv_df.iterrows():
                # Skip totally empty rows
                if not any(_cell_str(v) for v in row.tolist()):
                    continue
                inv_no = _cell_str(
                    _row_get(row, inv_map, "invoice_number", "")
                )
                linked_items = None
                if items_by_invoice:
                    linked_items = items_by_invoice.get(inv_no, [])
                    if not linked_items and "" in items_by_invoice and len(
                        invoice_frames
                    ) == 1:
                        # Single-invoice workbook: attach unkeyed items
                        linked_items = items_by_invoice.get("", [])
                    # Fall back to same-row item columns when no linked lines
                    if not linked_items:
                        linked_items = None
                results.append(
                    _build_invoice_from_row(
                        row, inv_map, filename, linked_items, reason=reason
                    )
                )

    # Case 2: only line-item style sheets — group by invoice number
    elif item_frames:
        grouped = {}
        for items_df, items_map, _ in item_frames:
            for _, row in items_df.iterrows():
                desc = _cell_str(
                    _row_get(row, items_map, "item_description", "")
                )
                if not desc:
                    continue
                inv_no = _cell_str(
                    _row_get(row, items_map, "invoice_number", "")
                ) or "UNKNOWN"
                grouped.setdefault(
                    inv_no, {"header": row, "map": items_map, "items": []}
                )
                grouped[inv_no]["items"].append(
                    {
                        "Source File": filename,
                        "Item Description": desc,
                        "HSN/SAC": _cell_str(
                            _row_get(row, items_map, "hsn_sac", "")
                        ),
                        "Quantity": float(
                            money(_row_get(row, items_map, "quantity", 1)) or 1
                        ),
                        "Unit Price (₹)": money(
                            _row_get(row, items_map, "unit_price", 0)
                        ),
                        "Line Amount (₹)": money(
                            _row_get(row, items_map, "line_amount", 0)
                        ),
                    }
                )

        for inv_no, bundle in grouped.items():
            header_row = bundle["header"]
            mapping = bundle["map"]
            # Prefer summed line amounts when totals missing
            if "total_amount" not in mapping:
                total = round(
                    sum(i["Line Amount (₹)"] for i in bundle["items"]), 2
                )
                built = _build_invoice_from_row(
                    header_row,
                    mapping,
                    filename,
                    bundle["items"],
                    reason=reason,
                )
                if not built.get("Invoice Number"):
                    built["Invoice Number"] = (
                        inv_no if inv_no != "UNKNOWN" else ""
                    )
                if built.get("Invoice Total (₹)", 0) == 0:
                    built["Invoice Total (₹)"] = total
                if built.get("Taxable Value (₹)", 0) == 0:
                    built["Taxable Value (₹)"] = total
                results.append(built)
            else:
                results.append(
                    _build_invoice_from_row(
                        header_row,
                        mapping,
                        filename,
                        bundle["items"],
                        reason=reason,
                    )
                )

    if not results:
        raise ValueError(
            "Could not detect invoice columns. "
            "Use headers like Supplier Name, Invoice Number, Taxable Value, etc."
        )

    return results


def parse_excel_file(file_bytes: bytes, filename: str):
    """Parse .xlsx/.xls invoice workbooks into one or more invoice results."""
    try:
        suffix = Path(filename).suffix.lower()
        engine = "openpyxl" if suffix == ".xlsx" else None
        sheets = pd.read_excel(
            BytesIO(file_bytes),
            sheet_name=None,
            engine=engine,
            dtype=object,
        )
        if not sheets:
            raise ValueError("Workbook has no sheets")
        return _parse_tabular_sheets(
            sheets, filename, source_label="Excel spreadsheet"
        )
    except Exception as e:
        return [
            with_review_fields(
                {
                    "Source File": filename,
                    "Supplier Name": f"Excel Error: {e}",
                    "Taxable Value (₹)": 0.0,
                    "Invoice Total (₹)": 0.0,
                    "_items": [],
                },
                confidence=0,
                reason="Excel parse failed",
            )
        ]


def parse_csv_file(file_bytes: bytes, filename: str):
    """Parse .csv invoice tables into one or more invoice results."""
    try:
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
        return _parse_tabular_sheets(
            {"CSV": df}, filename, source_label="CSV file"
        )
    except Exception as e:
        return [
            with_review_fields(
                {
                    "Source File": filename,
                    "Supplier Name": f"CSV Error: {e}",
                    "Taxable Value (₹)": 0.0,
                    "Invoice Total (₹)": 0.0,
                    "_items": [],
                },
                confidence=0,
                reason="CSV parse failed",
            )
        ]


# 1. DIRECT JSON PARSER
def parse_json_file(file_bytes: bytes, filename: str):
    try:
        content = json.loads(file_bytes.decode("utf-8"))
        if (
            "invoices" in content
            and isinstance(content["invoices"], list)
            and len(content["invoices"]) > 0
        ):
            inv = content["invoices"][0]
            supplier_obj = inv.get("supplier", {})
            supplier_name = (
                supplier_obj.get("name", "Unknown Supplier")
                if isinstance(supplier_obj, dict)
                else str(supplier_obj)
            )
            supplier_gstin = (
                supplier_obj.get("gstin", "")
                if isinstance(supplier_obj, dict)
                else ""
            )
            invoice_number = inv.get("invoice_number", "")
            invoice_date = inv.get("invoice_date", "")
            totals = inv.get("printed_totals", {})
            taxable = money(
                totals.get("taxable_total", inv.get("taxable_value", 0))
            )
            cgst = money(totals.get("cgst", inv.get("cgst", 0)))
            sgst = money(totals.get("sgst", inv.get("sgst", 0)))
            igst = money(totals.get("igst", inv.get("igst", 0)))
            total = money(
                totals.get(
                    "grand_total",
                    inv.get("total_amount", taxable + cgst + sgst + igst),
                )
            )
            item_rows = []
            for item in inv.get("lines", inv.get("items", [])):
                item_rows.append(
                    {
                        "Source File": filename,
                        "Item Description": item.get("description", ""),
                        "HSN/SAC": item.get("hsn_sac", ""),
                        "Quantity": float(item.get("quantity", 1) or 1),
                        "Unit Price (₹)": money(
                            item.get("rate", item.get("unit_price", 0))
                        ),
                        "Line Amount (₹)": money(
                            item.get(
                                "taxable_amount", item.get("line_amount", 0)
                            )
                        ),
                    }
                )
        else:
            supplier_name = content.get("supplier_name", "Unknown Supplier")
            supplier_gstin = content.get("supplier_gstin", "")
            invoice_number = content.get("invoice_number", "")
            invoice_date = content.get("invoice_date", "")
            taxable = money(content.get("taxable_value", 0))
            cgst = money(content.get("cgst", 0))
            sgst = money(content.get("sgst", 0))
            igst = money(content.get("igst", 0))
            total = money(
                content.get(
                    "total_amount", taxable + cgst + sgst + igst
                )
            )
            item_rows = []
            for item in content.get("items", []):
                item_rows.append(
                    {
                        "Source File": filename,
                        "Item Description": item.get("description", ""),
                        "HSN/SAC": item.get("hsn_sac", ""),
                        "Quantity": float(item.get("quantity", 1) or 1),
                        "Unit Price (₹)": money(item.get("unit_price", 0)),
                        "Line Amount (₹)": money(item.get("line_amount", 0)),
                    }
                )

        res = {
            "Source File": filename,
            "Supplier Name": supplier_name,
            "Supplier GSTIN": supplier_gstin,
            "Invoice Number": invoice_number,
            "Invoice Date": invoice_date,
            "Taxable Value (₹)": taxable,
            "Invoice Total (₹)": total,
            "_items": item_rows,
        }
        if igst > 0:
            res["IGST (₹)"] = igst
        else:
            if cgst > 0:
                res["CGST (₹)"] = cgst
            if sgst > 0:
                res["SGST (₹)"] = sgst
        return with_review_fields(
            res,
            confidence=100,
            reason="Parsed from structured JSON",
        )
    except Exception as e:
        return with_review_fields(
            {
                "Source File": filename,
                "Supplier Name": f"JSON Error: {e}",
                "Taxable Value (₹)": 0.0,
                "Invoice Total (₹)": 0.0,
                "_items": [],
            },
            confidence=0,
            reason="JSON parse failed",
        )


def _build_openai_user_content(
    file_bytes: bytes, filename: str, mime_type: str, suffix: str
):
    b64 = base64.b64encode(file_bytes).decode("utf-8")
    content = [{"type": "text", "text": EXTRACTION_PROMPT}]

    if suffix in [".png", ".jpg", ".jpeg", ".tif", ".tiff"]:
        effective_mime = mime_type if mime_type else "image/jpeg"
        content.append(
            {
                "type": "image_url",
                "image_url": {
                    "url": f"data:{effective_mime};base64,{b64}",
                },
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
        return None

    return content


STRUCTURED_SUFFIXES = {".json", ".xlsx", ".xls", ".csv"}


def is_structured_file(filename: str) -> bool:
    return Path(filename).suffix.lower() in STRUCTURED_SUFFIXES


# 2. CACHED VISION/MULTIMODAL PARSER (Prevents UI freezing & hanging loops)
@st.cache_data(show_spinner=False)
def extract_invoice_with_openai_cached(
    file_bytes: bytes, filename: str, mime_type: str, key: str
):
    """Return a list of invoice result dicts (one or more per file)."""
    suffix = Path(filename).suffix.lower()
    if suffix == ".json":
        return [parse_json_file(file_bytes, filename)]
    if suffix in {".xlsx", ".xls"}:
        return parse_excel_file(file_bytes, filename)
    if suffix == ".csv":
        return parse_csv_file(file_bytes, filename)

    try:
        client = OpenAI(api_key=key)
        user_content = _build_openai_user_content(
            file_bytes, filename, mime_type, suffix
        )
        if user_content is None:
            return []

        response = client.chat.completions.create(
            model=PRODUCTION_MODEL,
            messages=[{"role": "user", "content": user_content}],
            response_format={"type": "json_object"},
            temperature=1,
        )
        raw_data = json.loads(response.choices[0].message.content)

        cgst_val = money(raw_data.get("cgst", 0))
        sgst_val = money(raw_data.get("sgst", 0))
        igst_val = money(raw_data.get("igst", 0))

        res = {
            "Source File": filename,
            "Supplier Name": raw_data.get("supplier_name", ""),
            "Supplier GSTIN": raw_data.get("supplier_gstin", ""),
            "Invoice Number": raw_data.get("invoice_number", ""),
            "Invoice Date": raw_data.get("invoice_date", ""),
            "Taxable Value (₹)": money(raw_data.get("taxable_value", 0)),
            "Invoice Total (₹)": money(raw_data.get("total_amount", 0)),
            "_items": [
                {
                    "Source File": filename,
                    "Item Description": item.get("description", ""),
                    "HSN/SAC": item.get("hsn_sac", ""),
                    "Quantity": float(item.get("quantity", 1) or 1),
                    "Unit Price (₹)": money(item.get("unit_price", 0)),
                    "Line Amount (₹)": money(item.get("line_amount", 0)),
                }
                for item in raw_data.get("items", [])
            ],
        }

        if igst_val > 0:
            res["IGST (₹)"] = igst_val
        else:
            if cgst_val > 0:
                res["CGST (₹)"] = cgst_val
            if sgst_val > 0:
                res["SGST (₹)"] = sgst_val

        return [
            with_review_fields(
                res,
                confidence=normalize_confidence(raw_data.get("confidence", 50)),
                reason=str(raw_data.get("confidence_reason", "") or ""),
            )
        ]
    except Exception as e:
        st.error(f"Error processing {filename}: {str(e)}")
        return []


# Build Formatted Excel Workbook
def create_excel_workbook(summary_df: pd.DataFrame, items_df: pd.DataFrame):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="Invoice Summary", index=False)
        items_df.to_excel(writer, sheet_name="Line Items", index=False)

        for ws in writer.book.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions

            header_fill = PatternFill(
                start_color="1F4E78", end_color="1F4E78", fill_type="solid"
            )
            header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")

            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(
                    horizontal="center", vertical="center"
                )

            for col in ws.columns:
                max_len = max(len(str(cell.value or "")) for cell in col)
                col_letter = get_column_letter(col[0].column)
                ws.column_dimensions[col_letter].width = max(max_len + 3, 12)

    output.seek(0)
    return output


# File Upload UI
uploaded_files = st.file_uploader(
    "Upload Files (PDF, Images, JSON, Excel, or CSV)",
    type=["pdf", "png", "jpg", "jpeg", "json", "xlsx", "xls", "csv"],
    accept_multiple_files=True,
)

if uploaded_files:
    needs_api_key = any(
        not is_structured_file(uploaded.name) for uploaded in uploaded_files
    )
    if needs_api_key and not api_key:
        st.error(
            "Please enter your OpenAI API Key in the sidebar or secrets "
            "(required for PDF/image files). JSON, Excel, and CSV can be parsed without it."
        )
    else:
        parsed_summaries = []
        parsed_items = []

        with st.spinner("Processing files..."):
            for uploaded in uploaded_files:
                file_bytes = uploaded.getvalue()
                results = extract_invoice_with_openai_cached(
                    file_bytes, uploaded.name, uploaded.type, api_key
                )

                for result in results or []:
                    parsed_summaries.append(
                        {k: v for k, v in result.items() if not k.startswith("_")}
                    )
                    for item in result.get("_items", []):
                        parsed_items.append(item)

        if parsed_summaries:
            st.success("Parsing is successful")

            st.subheader("Extracted Invoice")
            summary_df = pd.DataFrame(parsed_summaries)
            if "Confidence (%)" not in summary_df.columns:
                summary_df["Confidence (%)"] = 50
            if "Confidence Reason" not in summary_df.columns:
                summary_df["Confidence Reason"] = ""

            summary_df["Needs Review"] = (
                summary_df["Confidence (%)"].fillna(0).astype(float)
                <= confidence_threshold
            )

            if "reviewed_map" not in st.session_state:
                st.session_state.reviewed_map = {}
            current_files = set(summary_df["Source File"].astype(str))
            st.session_state.reviewed_map = {
                k: v
                for k, v in st.session_state.reviewed_map.items()
                if k in current_files
            }
            summary_df["Reviewed"] = (
                summary_df["Source File"]
                .astype(str)
                .map(lambda f: bool(st.session_state.reviewed_map.get(f, False)))
            )

            # Keep review columns visible near the front
            preferred_order = [
                "Source File",
                "Confidence (%)",
                "Needs Review",
                "Reviewed",
                "Confidence Reason",
                "Supplier Name",
                "Supplier GSTIN",
                "Invoice Number",
                "Invoice Date",
                "Taxable Value (₹)",
                "CGST (₹)",
                "SGST (₹)",
                "IGST (₹)",
                "Invoice Total (₹)",
            ]
            ordered_cols = [c for c in preferred_order if c in summary_df.columns]
            ordered_cols += [c for c in summary_df.columns if c not in ordered_cols]
            summary_df = summary_df[ordered_cols]

            low_count = int(summary_df["Needs Review"].sum())
            if low_count:
                st.warning(
                    f"{low_count} invoice(s) have confidence ≤ {confidence_threshold}%. "
                    "Edit the extracted values if needed, then tick Reviewed for each "
                    "before downloading the report."
                )

            edited_summary = st.data_editor(
                summary_df,
                num_rows="dynamic",
                use_container_width=True,
                column_config={
                    "Confidence (%)": st.column_config.NumberColumn(
                        "Confidence (%)",
                        help="Model confidence for this extraction (0–100)",
                        min_value=0,
                        max_value=100,
                        format="%d",
                    ),
                    "Needs Review": st.column_config.CheckboxColumn(
                        "Needs Review",
                        help="Auto-flagged when confidence is at or below the threshold",
                        disabled=True,
                    ),
                    "Reviewed": st.column_config.CheckboxColumn(
                        "Reviewed",
                        help="Mark after you have checked and corrected this invoice",
                    ),
                    "Confidence Reason": st.column_config.TextColumn(
                        "Confidence Reason",
                        help="Why the model assigned this confidence",
                        width="medium",
                    ),
                },
                key="invoice_summary_editor",
            )

            for _, row in edited_summary.iterrows():
                st.session_state.reviewed_map[str(row["Source File"])] = bool(
                    row.get("Reviewed", False)
                )

            st.subheader("Extracted Line Items")
            items_df = (
                pd.DataFrame(parsed_items)
                if parsed_items
                else pd.DataFrame(
                    columns=[
                        "Source File",
                        "Item Description",
                        "HSN/SAC",
                        "Quantity",
                        "Unit Price (₹)",
                        "Line Amount (₹)",
                    ]
                )
            )
            edited_items = st.data_editor(
                items_df,
                num_rows="dynamic",
                use_container_width=True,
                key="invoice_items_editor",
            )

            # Recompute needs-review from edited confidence in case user changed scores
            needs_review = (
                edited_summary["Confidence (%)"].fillna(0).astype(float)
                <= confidence_threshold
            )
            reviewed = edited_summary.get(
                "Reviewed", pd.Series([False] * len(edited_summary))
            ).fillna(False).astype(bool)
            pending_review = needs_review & ~reviewed
            pending_count = int(pending_review.sum())

            export_summary = edited_summary.drop(
                columns=["Needs Review", "Reviewed"], errors="ignore"
            )

            if pending_count:
                pending_files = edited_summary.loc[
                    pending_review, "Source File"
                ].tolist()
                st.error(
                    "Human review required before generating the report. "
                    f"Still pending ({pending_count}): "
                    + ", ".join(str(f) for f in pending_files)
                )
                st.download_button(
                    label="Download Excel Report",
                    data=b"",
                    file_name="bills_summary.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    disabled=True,
                )
            else:
                if low_count:
                    st.info("All low-confidence invoices have been reviewed.")
                excel_data = create_excel_workbook(export_summary, edited_items)
                st.download_button(
                    label="Download Excel Report",
                    data=excel_data.getvalue(),
                    file_name="bills_summary.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                )
