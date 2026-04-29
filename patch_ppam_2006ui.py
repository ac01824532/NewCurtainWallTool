import io
import os
import re
import sys
import zipfile

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
ICONS_DIR = os.path.join(BASE_DIR, "icons")
CUSTOM_XML_14 = os.path.join(BASE_DIR, "customUI14.xml")

ICON_ORDER = [
    "ic_config",
    "ic_hline",
    "ic_vline",
    "ic_glass",
    "ic_alum",
    "ic_spg",
    "ic_open",
    "ic_louver",
    "ic_exclude",
    "ic_generate",
    "ic_preview",
    "ic_clear",
    "ic_toggle",
    "ic_hide",
    "ic_delete_src",
    "ic_lock",
    "ic_unlock",
    "ic_smartline",
    "ic_rect",
    "ic_poly_point",
    "ic_poly_build",
    "ic_poly_extend",
    "ic_poly_clear",
]

RID_TO_ICON = {f"rId{i}": name for i, name in enumerate(ICON_ORDER, start=1)}
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
REL_TYPE_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"


def usage():
    raise SystemExit("Usage: python patch_ppam_2006ui.py input.ppam output.ppam")


def build_root_rels():
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<Relationships xmlns="{REL_NS}">'
        '<Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="ppt/presentation.xml" Id="rId1"/>'
        '<Relationship Id="rIdCustomUI" Type="http://schemas.microsoft.com/office/2006/relationships/ui/extensibility" '
        'Target="customUI/customUI.xml"/>'
        '</Relationships>'
    ).encode("utf-8")


def build_custom_rels():
    lines = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        f'<Relationships xmlns="{REL_NS}">',
    ]
    for name in ICON_ORDER:
        lines.append(f'  <Relationship Id="{name}" Type="{REL_TYPE_IMAGE}" Target="images/{name}.png"/>')
    lines.append("</Relationships>")
    return "\n".join(lines).encode("utf-8")


def build_custom_xml():
    text = open(CUSTOM_XML_14, "r", encoding="utf-8-sig").read()
    text = text.replace('xmlns="http://schemas.microsoft.com/office/2009/07/customui"', 'xmlns="http://schemas.microsoft.com/office/2006/01/customui"')
    text = re.sub(r'\s+xmlns:r="[^"]+"', "", text)

    def repl(match):
        rid = match.group(1)
        icon = RID_TO_ICON.get(rid)
        if not icon:
            raise ValueError(f"Unknown ribbon image relationship id: {rid}")
        return f' image="{icon}"'

    text = re.sub(r'\s+r:id="([^"]+)"', repl, text)
    return text.encode("utf-8")


def patch_content_types(raw):
    text = raw.lstrip(b"\xef\xbb\xbf").decode("utf-8")
    if 'Extension="png"' not in text and "image/png" not in text:
        text = text.replace("</Types>", '  <Default Extension="png" ContentType="image/png"/>\n</Types>')
    return text.encode("utf-8")


def main():
    if len(sys.argv) != 3:
        usage()
    input_ppam = sys.argv[1]
    output_ppam = sys.argv[2]
    if not os.path.exists(input_ppam):
        raise SystemExit(f"Input PPAM not found: {input_ppam}")
    if not os.path.exists(CUSTOM_XML_14):
        raise SystemExit(f"customUI14.xml not found: {CUSTOM_XML_14}")

    missing = [name for name in ICON_ORDER if not os.path.exists(os.path.join(ICONS_DIR, f"{name}.png"))]
    if missing:
        raise SystemExit(f"Missing icons: {missing}")

    custom_xml = build_custom_xml()
    custom_rels = build_custom_rels()
    root_rels = build_root_rels()
    icon_data = {
        f"customUI/images/{name}.png": open(os.path.join(ICONS_DIR, f"{name}.png"), "rb").read()
        for name in ICON_ORDER
    }

    replace = {
        "[Content_Types].xml",
        "_rels/.rels",
        "customUI/customUI.xml",
        "customUI/customUI14.xml",
        "customUI/_rels/customUI.xml.rels",
        "customUI/_rels/customUI14.xml.rels",
    }

    with zipfile.ZipFile(input_ppam, "r") as zin:
        content_types = patch_content_types(zin.read("[Content_Types].xml"))
        entries = [
            ("[Content_Types].xml", content_types, zipfile.ZIP_DEFLATED),
            ("_rels/.rels", root_rels, zipfile.ZIP_STORED),
        ]
        for info in zin.infolist():
            if info.filename in replace:
                continue
            if info.filename.startswith("customUI/images/"):
                continue
            if info.filename.startswith("customUI/_rels/"):
                continue
            entries.append((info, zin.read(info.filename), None))

    entries.append(("customUI/customUI.xml", custom_xml, zipfile.ZIP_STORED))
    entries.append(("customUI/_rels/customUI.xml.rels", custom_rels, zipfile.ZIP_STORED))
    for path, data in icon_data.items():
        entries.append((path, data, zipfile.ZIP_STORED))

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zout:
        for name_or_info, data, compress in entries:
            if compress is None:
                zout.writestr(name_or_info, data)
            else:
                zout.writestr(name_or_info, data, compress_type=compress)

    with open(output_ppam, "wb") as f:
        f.write(buf.getvalue())

    print(f"[DONE] {output_ppam}")
    print(f"       {os.path.getsize(output_ppam):,} bytes")


if __name__ == "__main__":
    main()

