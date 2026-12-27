from pathlib import Path

NEW_PARTY = r"""PARTY = r'''    gstin = s(row.get("Party GSTIN")).upper()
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

'''"""

src = Path("apply_changes.py")
if not src.exists():
    raise SystemExit("apply_changes.py not found in this folder.")
text = src.read_text(encoding="utf-8")
start = text.find("PARTY = r'''")
if start < 0:
    raise SystemExit("Could not find the PARTY block in apply_changes.py - nothing changed.")
end = text.find("'''", start + len("PARTY = r'''")) + 3
if end < start + 15:
    raise SystemExit("Could not find the end of the PARTY block - nothing changed.")
new = text[:start] + NEW_PARTY + text[end:]
compile(new, "apply_changes.py", "exec")
Path("apply_changes_backup.py").write_text(text, encoding="utf-8")
src.write_text(new, encoding="utf-8")
print("apply_changes.py updated (backup: apply_changes_backup.py).")
print("Next: python apply_changes.py app.py   then   streamlit run app_updated.py")