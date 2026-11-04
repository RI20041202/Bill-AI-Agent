import json
import os
from io import BytesIO
from pathlib import Path

import pandas as pd
import streamlit as st
from google import genai
from google.genai import types
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# Page Configuration
st.set_page_config(page_title="Purchase Bill AI Agent", layout="wide")
st.title("Purchase Bill AI Agent")
st.caption("Automated document extraction to excel")

# Load API Key from Environment or Streamlit Secrets automatically
api_key = os.getenv("GEMINI_API_KEY", "")

if not api_key:
    try:
        api_key = st.secrets["GEMINI_API_KEY"]
    except Exception:
        pass

with st.sidebar:
    st.header("Configuration")
    if not api_key:
        api_key = st.text_input(
            "Gemini API Key",
            type="password",
            help="Enter your API key if not configured in secrets.",
        )
    else:
        st.success("API Key loaded automatically")

# Using the stable general production model identifier
PRODUCTION_MODEL = "gemini-3.8-flash"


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
        return res
    except Exception as e:
        return {
            "Source File": filename,
            "Supplier Name": f"JSON Error: {e}",
            "Taxable Value (₹)": 0.0,
            "Invoice Total (₹)": 0.0,
            "_items": [],
        }


# 2. CACHED VISION/MULTIMODAL PARSER (Prevents UI freezing & hanging loops)
@st.cache_data(show_spinner=False)
def extract_invoice_with_gemini_cached(
    file_bytes: bytes, filename: str, mime_type: str, key: str
):
    suffix = Path(filename).suffix.lower()
    if suffix == ".json":
        return parse_json_file(file_bytes, filename)

    try:
        client = genai.Client(api_key=key)
        prompt = """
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
        """

        contents = []
        if suffix in [".png", ".jpg", ".jpeg", ".tif", ".tiff"]:
            effective_mime = mime_type if mime_type else "image/jpeg"
            contents.append(
                types.Part.from_bytes(data=file_bytes, mime_type=effective_mime)
            )
        elif suffix == ".pdf":
            contents.append(
                types.Part.from_bytes(data=file_bytes, mime_type="application/pdf")
            )
        else:
            return None

        contents.append(prompt)

        response = client.models.generate_content(
            model=PRODUCTION_MODEL,
            contents=contents,
            config=types.GenerateContentConfig(
                response_mime_type="application/json",
                temperature=0.0,
            ),
        )
        raw_data = json.loads(response.text)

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

        return res
    except Exception as e:
        st.error(f"Error processing {filename}: {str(e)}")
        return None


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
    "Upload Files (PDF, Images, or JSON)",
    type=["pdf", "png", "jpg", "jpeg", "json"],
    accept_multiple_files=True,
)

if uploaded_files:
    if not api_key:
        st.error("Please enter your Gemini API Key in the sidebar or secrets.")
    else:
        parsed_summaries = []
        parsed_items = []

        with st.spinner("Processing files..."):
            for uploaded in uploaded_files:
                file_bytes = uploaded.getvalue()
                result = extract_invoice_with_gemini_cached(
                    file_bytes, uploaded.name, uploaded.type, api_key
                )

                if result:
                    parsed_summaries.append(
                        {k: v for k, v in result.items() if not k.startswith("_")}
                    )
                    for item in result.get("_items", []):
                        parsed_items.append(item)

        if parsed_summaries:
            st.success("Parsing is successful")

            st.subheader("Extracted Invoice")
            summary_df = pd.DataFrame(parsed_summaries)
            edited_summary = st.data_editor(
                summary_df, num_rows="dynamic", use_container_width=True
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
                items_df, num_rows="dynamic", use_container_width=True
            )

            excel_data = create_excel_workbook(edited_summary, edited_items)

            st.download_button(
                label="Download Excel Report",
                data=excel_data.getvalue(),
                file_name="bills_summary.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
            )