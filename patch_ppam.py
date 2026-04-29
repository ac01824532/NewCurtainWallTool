# patch_ppam.py  (v3 鈥?accepts command-line args for INPUT/OUTPUT)
# Usage:
#   python patch_ppam.py                          (patches V5 鈫?V5_patched)
#   python patch_ppam.py raw.ppam output.ppam    (patches raw 鈫?output)

import os
import io
import sys
import zipfile

BASE_DIR    = os.path.dirname(os.path.abspath(__file__))

if len(sys.argv) == 3:
    INPUT_PPAM  = sys.argv[1]
    OUTPUT_PPAM = sys.argv[2]
else:
    INPUT_PPAM  = os.path.join(BASE_DIR, "CurtainWallTool_V5.ppam")
    OUTPUT_PPAM = os.path.join(BASE_DIR, "CurtainWallTool_V5_patched.ppam")
ICONS_DIR   = os.path.join(BASE_DIR, "icons")
CUSTOM_XML  = os.path.join(BASE_DIR, "customUI14.xml")

# Order matches rId1..rId23 in customUI14.xml
ICON_ORDER = [
    "ic_config",     # rId1  - Setup: Config
    "ic_hline",      # rId2  - Setup: H-Line
    "ic_vline",      # rId3  - Setup: V-Line
    "ic_glass",      # rId4  - Tag: Glass
    "ic_alum",       # rId5  - Tag: Alum
    "ic_spg",        # rId6  - Tag: SPG
    "ic_open",       # rId7  - Tag: Open
    "ic_louver",     # rId8  - Tag: Louver
    "ic_exclude",    # rId9  - Tag: Exclude
    "ic_generate",   # rId10 - Actions: Generate
    "ic_preview",    # rId11 - Actions: Preview
    "ic_clear",      # rId12 - Actions: Clear
    "ic_toggle",     # rId13 - Protection: Toggle
    "ic_hide",       # rId14 - Protection: Hide Src
    "ic_delete_src", # rId15 - Protection: Del Src
    "ic_lock",       # rId16 - Protection: Lock
    "ic_unlock",     # rId17 - Protection: Unlock
    "ic_smartline",  # rId18 - Actions: Split Unit
    "ic_rect",       # rId19 - Draw: Rect
    "ic_poly_point", # rId20 - Draw: Poly Pt
    "ic_poly_build", # rId21 - Draw: Build Poly
    "ic_poly_extend",# rId22 - Draw: Extend Poly
    "ic_poly_clear", # rId23 - Draw: Clear Pts
]

REL_TYPE_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
REL_NS         = "http://schemas.openxmlformats.org/package/2006/relationships"

# 鈹€鈹€ Build customUI/_rels/customUI14.xml.rels content 鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€
def build_rels_xml():
    lines = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        f'<Relationships xmlns="{REL_NS}">',
    ]
    for i, name in enumerate(ICON_ORDER, start=1):
        lines.append(
            f'  <Relationship Id="rId{i}"'
            f' Type="{REL_TYPE_IMAGE}"'
            f' Target="images/{name}.png"/>'
        )
    lines.append('</Relationships>')
    return '\n'.join(lines).encode('utf-8')

# 鈹€鈹€ Patch [Content_Types].xml via safe string replacement 鈹€鈹€鈹€鈹€鈹€鈹€鈹€
def patch_content_types(raw_bytes):
    text = raw_bytes.lstrip(b'\xef\xbb\xbf').decode('utf-8')
    if 'Extension="png"' in text or 'image/png' in text:
        print("  [Content_Types] PNG entry already present 鈥?skipping.")
        return text.encode('utf-8')
    insert = '  <Default Extension="png" ContentType="image/png"/>\n'
    patched = text.replace('</Types>', insert + '</Types>')
    if patched == text:
        print("  [Content_Types] WARNING: </Types> not found 鈥?appending fallback.")
        patched = text.rstrip() + '\n' + insert.strip() + '\n'
    else:
        print("  [Content_Types] Added PNG entry.")
    return patched.encode('utf-8')

# 鈹€鈹€ Validation 鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€
def validate():
    errors = []
    if not os.path.exists(INPUT_PPAM):
        errors.append(f"Input PPAM not found: {INPUT_PPAM}")
    if not os.path.exists(CUSTOM_XML):
        errors.append(f"customUI14.xml not found: {CUSTOM_XML}")
    missing = [n for n in ICON_ORDER
               if not os.path.exists(os.path.join(ICONS_DIR, f"{n}.png"))]
    if missing:
        errors.append(f"Missing icons: {missing}")
    if errors:
        for e in errors:
            print(f"ERROR: {e}")
        raise SystemExit(1)
    print(f"[OK] Inputs valid ({len(ICON_ORDER)} icons).")

# 鈹€鈹€ Main 鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€
def patch():
    validate()

    new_xml   = open(CUSTOM_XML, 'rb').read()
    rels_xml  = build_rels_xml()
    icon_data = {
        f"customUI/images/{n}.png":
            open(os.path.join(ICONS_DIR, f"{n}.png"), 'rb').read()
        for n in ICON_ORDER
    }

    REPLACE = {
        '[Content_Types].xml',
        'customUI/customUI14.xml',
        'customUI/_rels/customUI14.xml.rels',
    }

    z_in = zipfile.ZipFile(INPUT_PPAM, 'r')
    raw_ct = z_in.read('[Content_Types].xml')

    entries = []

    # 1. [Content_Types].xml 鈥?always first
    entries.append(('[Content_Types].xml',
                    patch_content_types(raw_ct),
                    zipfile.ZIP_DEFLATED))

    # 2. All existing entries except replaced ones AND old image files
    for info in z_in.infolist():
        if info.filename in REPLACE:
            continue
        if info.filename.startswith('customUI/images/'):
            continue  # skip old images; fresh copies added below
        if info.filename.startswith('customUI/_rels/'):
            continue  # skip old rels; fresh copy added below
        entries.append((info, z_in.read(info.filename), None))

    # 3. New customUI14.xml
    entries.append(('customUI/customUI14.xml',
                    new_xml,
                    zipfile.ZIP_STORED))

    # 4. NEW: _rels file that links images to customUI14.xml
    entries.append(('customUI/_rels/customUI14.xml.rels',
                    rels_xml,
                    zipfile.ZIP_STORED))

    # 5. Icon PNG files
    for path, data in icon_data.items():
        entries.append((path, data, zipfile.ZIP_STORED))

    z_in.close()

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w') as z_out:
        for item in entries:
            name_or_info, data, compress = item
            if compress is not None:
                z_out.writestr(name_or_info, data, compress_type=compress)
            else:
                z_out.writestr(name_or_info, data)

    with open(OUTPUT_PPAM, 'wb') as f:
        f.write(buf.getvalue())

    # 鈹€鈹€ Summary 鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€鈹€
    print(f"\n[DONE] {OUTPUT_PPAM}")
    print(f"       {os.path.getsize(OUTPUT_PPAM):,} bytes\n")
    print("Contents:")
    with zipfile.ZipFile(OUTPUT_PPAM, 'r') as z:
        for info in z.infolist():
            tag = " <-- NEW" if ("images/" in info.filename or
                                  "_rels/customUI14" in info.filename) else ""
            print(f"  {info.filename:<52} {info.file_size:>8,}{tag}")

if __name__ == '__main__':
    patch()

