import requests

company = input("Tally company name [Enterprise-Infotech]: ").strip() or "Enterprise-Infotech"
ledger = input("Ledger name [Altair Enterprises]: ").strip() or "Altair Enterprises"
url = input("Tally URL [http://localhost:9000]: ").strip() or "http://localhost:9000"

xml = f"""<ENVELOPE><HEADER><VERSION>1</VERSION><TALLYREQUEST>Export</TALLYREQUEST>
<TYPE>Object</TYPE><SUBTYPE>Ledger</SUBTYPE><ID TYPE="Name">{ledger}</ID></HEADER>
<BODY><DESC><STATICVARIABLES><SVCURRENTCOMPANY>{company}</SVCURRENTCOMPANY>
<SVEXPORTFORMAT>$$SysName:XML</SVEXPORTFORMAT></STATICVARIABLES>
<FETCHLIST><FETCH>*</FETCH></FETCHLIST></DESC></BODY></ENVELOPE>"""

text = requests.post(url, data=xml.encode("utf-8"), headers={"Content-Type": "application/xml"}, timeout=25).text
open("ledger_export.xml", "w", encoding="utf-8").write(text)
print(text[:6000])
print("\nAlso saved to ledger_export.xml in this folder.")