import re
import sys
from pathlib import Path

HELPERS = r'''LAST_MASTERS = [""]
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


'''

SIDEBAR = r'''    if st.button("Clear Cache & Reset"):
        save_state({})
        st.session_state.clear()
        st.cache_data.clear()
        st.rerun()
'''

PARTY = r'''    gstin = s(row.get("Party GSTIN")).upper()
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

'''

MAIN = r'''uploaded_files = st.file_uploader(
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
'''


def cut(text, start, end, new):
    a = text.find(start)
    b = len(text) if end is None else text.find(end, a + 1)
    if a < 0 or b < 0:
        sys.exit(f"Could not find: {start!r}. Use your ORIGINAL app.py; nothing was written.")
    return text[:a] + new + text[b:]


def remove_uploader_block(text):
    return re.sub(
        r"(?ms)^[^\n]*=\s*st\.file_uploader\([^\n]*(?:\n[^\n]*)*?\)\s*\n?",
        "",
        text,
    )


def fix_fstring_quotes(text):
    return re.sub(
        r'f"([^"\n]*?\'[^"\n]*?)"',
        lambda m: 'f"' + m.group(1).replace("'", '"') + '"',
        text,
    )


src = Path(sys.argv[1])
t = src.read_text(encoding="utf-8")
t = cut(t, "import json", "import os", "import hashlib\nimport html\nimport json\n")
t = cut(t, "with st.sidebar:", "    st.header(", HELPERS + "with st.sidebar:\n")
t = cut(t, "    auto_push = st.checkbox(", "_extra_names =", SIDEBAR + "\n\n")
t = cut(t, "    if not is_cash:\n        gstin_xml", "    masters += msg.format(\n        f'<LEDGER ACTION=\"Create\" NAME=\"{account_ledger}\"", PARTY)
t = cut(t, "    for name, value in zip(tax_names, tax_values):\n        if value > 0:\n            masters", '    if abs(a["round_off"])', "")
t = cut(t, "<PARTYLEDGERNAME>{party_name}", "\n", "<PARTYLEDGERNAME>{party_name}</PARTYLEDGERNAME>{gst_voucher}")

if 'return " | WHAT TO CHECK: a ledger name' in t and t.rstrip().endswith('could not be auto-created."'):
    t = t.rstrip() + "\n    return \"\"\n"

t = remove_uploader_block(t)
t = t.rstrip() + "\n\n" + MAIN

try:
    compile(t, "app_updated.py", "exec")
except SyntaxError:
    t = fix_fstring_quotes(t)
    compile(t, "app_updated.py", "exec")

out = src.with_name("app_updated.py")
out.write_text(t, encoding="utf-8")
print("Created", out)