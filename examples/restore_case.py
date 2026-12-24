"""LibreOffice lowercases sheet names inside formulas when it saves ('Old BS' -> 'old bs').
Excel keeps the typed case, so restore the original spelling in the sample files."""
import os
import shutil
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
FIXES = {
    "lbo_with_errors.xlsx": [("&apos;old bs&apos;!e4", "&apos;Old BS&apos;!E4"), ("[1]comps!b4", "[1]Comps!B4")],
    "dcf_with_errors.xlsx": [("&apos;wacc build&apos;!c3", "&apos;WACC Build&apos;!C3")],
}

for fname, fixes in FIXES.items():
    path = os.path.join(HERE, fname)
    tmp = path + ".tmp"
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("xl/worksheets/"):
                text = data.decode("utf-8")
                for a, b in fixes:
                    text = text.replace(a, b)
                data = text.encode("utf-8")
            zout.writestr(item, data)
    shutil.move(tmp, path)
    print("fixed", fname)
