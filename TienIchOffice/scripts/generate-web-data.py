import json
import re
from pathlib import Path

root = Path(__file__).resolve().parent.parent
out = root / "src" / "TienIchOffice.WebCore" / "data"
out.mkdir(parents=True, exist_ok=True)

# 1. banks.json + banks-data.js
banks = []
for line in (root / "assets" / "data" / "banks.tsv").read_text(encoding="utf-8").splitlines():
    parts = line.split("\t")
    if len(parts) >= 2:
        banks.append({"name": parts[0].strip(), "bin": parts[1].strip()})
banks_json = json.dumps(banks, ensure_ascii=False, separators=(",", ":"))
(out / "banks.json").write_text(banks_json, encoding="utf-8")
(out / "banks-data.js").write_text("window.TIENICH_BANKS=" + banks_json + ";", encoding="utf-8")

# 2. unikey-data.json + unikey-data.js
cs = (root / "src" / "TienIchOffice.Core" / "Text" / "UniKeyTables.generated.cs").read_text(encoding="utf-8")
def extract_arr(name):
    m = re.search(rf"{name}\s*=\s*\{{([^}}]+)\}}", cs)
    if not m:
        raise RuntimeError("Missing array " + name)
    return [int(x.strip(), 0) for x in m.group(1).split(",") if x.strip()]

unikey = {
    "unicode": extract_arr("Unicode"),
    "tcvn": extract_arr("Tcvn"),
    "vni": extract_arr("Vni"),
}
unikey_json = json.dumps(unikey, separators=(",", ":"))
(out / "unikey-data.json").write_text(unikey_json, encoding="utf-8")
(out / "unikey-data.js").write_text("window.TIENICH_UNIKEY=" + unikey_json + ";", encoding="utf-8")

# 3. address-data.json + address-data.js
rows = json.loads((root / "assets" / "data" / "embedded-rows.json").read_text(encoding="utf-8"))
addr_json = json.dumps(rows, ensure_ascii=False, separators=(",", ":"))
(out / "address-data.json").write_text(addr_json, encoding="utf-8")
(out / "address-data.js").write_text("window.TIENICH_ADDRESS_ROWS=" + addr_json + ";", encoding="utf-8")

print(f"Generated banks={len(banks)}, unikey={len(unikey['unicode'])}, address_rows={len(rows)}")
