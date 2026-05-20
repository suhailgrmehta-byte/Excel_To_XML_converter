import argparse
import pandas as pd
from rapidfuzz import process
from lxml import etree

def map_ledger(vendor, coa_list):
    match = process.extractOne(vendor, coa_list)
    return match[0] if match else "Suspense Purchase Mapping"

def run(inp, coa, out):
    df = pd.read_csv(inp)
    coa_df = pd.read_csv(coa)
    ledgers = coa_df["Ledger Name"].dropna().astype(str).tolist()

    root = etree.Element("ENVELOPE")
    body = etree.SubElement(root, "BODY")
    data = etree.SubElement(etree.SubElement(body, "IMPORTDATA"), "REQUESTDATA")

    for i, r in df.iterrows():
        msg = etree.SubElement(data, "TALLYMESSAGE")
        v = etree.SubElement(msg, "VOUCHER", VCHTYPE="Purchase", ACTION="Create")
        etree.SubElement(v, "DATE").text = pd.to_datetime(r["Invoice Date"]).strftime("%Y%m%d")
        etree.SubElement(v, "VOUCHERNUMBER").text = f"PUR-{i+1:06d}"
        etree.SubElement(v, "PARTYLEDGERNAME").text = str(r["Supplier Name"])
        etree.SubElement(v, "PERSISTEDVIEW").text = "Accounting Voucher View"
        etree.SubElement(v, "NARRATION").text = f"Auto from GSTR-2B; Ledger={map_ledger(str(r['Supplier Name']), ledgers)}"

    with open(out, "wb") as f:
        f.write(etree.tostring(root, pretty_print=True, encoding="utf-8", xml_declaration=True))

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", required=True)
    ap.add_argument("--coa", required=True)
    ap.add_argument("--out", required=True)
    a = ap.parse_args()
    run(a.input, a.coa, a.out)
