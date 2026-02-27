#!/usr/bin/env python3
"""Generate KML for Empty Spaces Montreal with two toggleable layers."""

import os
import sys

import openpyxl

BASE_URL = "https://brovalex.github.io/emptyspaces/images/"
IMAGES_DIR = "images"


def resolve_image_filename(excel_name):
    """Map an image filename from Excel to the actual lowercase file on disk.

    Handles .jpg -> .jpeg extension mismatch for hash-named files.
    Returns the resolved lowercase filename, or None if not found.
    """
    lower = excel_name.strip().lower()
    if os.path.isfile(os.path.join(IMAGES_DIR, lower)):
        return lower
    # Try swapping .jpg -> .jpeg
    if lower.endswith(".jpg"):
        alt = lower[:-4] + ".jpeg"
        if os.path.isfile(os.path.join(IMAGES_DIR, alt)):
            return alt
    return None


def classify_placemark(images):
    """Classify a placemark as 'own' or 'scraped' based on image prefixes.

    - IMG_*, googlemaps*, googplemaps*, hash-named .jpeg -> OWN
    - im_* only -> SCRAPED
    - Mixed -> OWN (user visited those locations)
    """
    has_own = False
    has_scraped = False
    for img in images:
        lower = img.lower()
        if lower.startswith("im_"):
            has_scraped = True
        else:
            has_own = True
    # Mixed goes to OWN; pure scraped stays SCRAPED
    if has_own:
        return "own"
    if has_scraped:
        return "scraped"
    return "own"  # fallback


def parse_images(ext_photos, int_photos):
    """Parse comma-separated image filenames from Excel columns E and F."""
    raw = ext_photos or ""
    if int_photos:
        raw += "," + int_photos
    parts = [p.strip() for p in raw.split(",") if p.strip()]
    return parts


def build_description(row, resolved_images):
    """Build the HTML description for a placemark."""
    parts = []

    # Images
    for img_file in resolved_images:
        url = BASE_URL + img_file
        parts.append(f'<img src="{url}" width="300" />')

    # Street View link
    lat, lon = row[2], row[3]
    if lat and lon:
        sv_url = f"http://maps.google.com/maps?q=&amp;layer=c&amp;cbll={lat},{lon}"
        parts.append(f'<br /><a href="{sv_url}" target="_blank">Google Street View</a>')

    # Property details
    fields = [
        ("For sale/rent", row[6]),
        ("SQFT", row[7]),
        ("Rent", row[8]),
        ("Taxes", row[9]),
        ("Features", row[10]),
    ]
    parts.append("<br />")
    for label, val in fields:
        if val and str(val) != "None":
            parts.append(f"<br />{label}: {val}")

    # Contact
    if row[11] and str(row[11]) != "None":
        parts.append(f"<br /><br />Contact: {row[11]}")
        if row[12] and str(row[12]) != "None":
            parts.append(f"<br />{row[12]}")

    # Last business
    if row[13] and str(row[13]) != "None":
        parts.append(f"<br /><br />Last business: {row[13]}")

    # Notes
    if row[14] and str(row[14]) != "None":
        parts.append(f"<br /><br />Notes:<br />{row[14]}")

    return "".join(parts)


def make_placemark(row):
    """Build placemark data from a spreadsheet row.

    Returns (name, desc_html, styleUrl, coordinates, category) or (None,)*5.
    """
    civic = str(row[0].value) if row[0].value else ""
    street = str(row[1].value) if row[1].value else ""
    name = f"{civic} {street}".strip()

    lat = row[2].value
    lon = row[3].value
    if not lat or not lon:
        return (None, None, None, None, None)

    # Parse and resolve images
    raw_images = parse_images(
        row[4].value if row[4].value else "",
        row[5].value if row[5].value else "",
    )
    resolved = []
    for img in raw_images:
        resolved_name = resolve_image_filename(img)
        if resolved_name:
            resolved.append(resolved_name)

    category = classify_placemark(raw_images)

    # Build values list for description
    row_values = [c.value for c in row]
    desc_html = build_description(row_values, resolved)

    coords = f"{lon},{lat},0.0"
    return (name, desc_html, "#default", coords, category)


def generate_kml(xlsx_path, output_path="emptyspaces.kml"):
    wb = openpyxl.load_workbook(xlsx_path)
    ws = wb.worksheets[0]

    own_placemarks = []
    scraped_placemarks = []
    skipped = 0

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        result = make_placemark(row)
        if result[0] is None:
            skipped += 1
            continue
        name, desc_html, style, coords, category = result
        if category == "scraped":
            scraped_placemarks.append((name, desc_html, style, coords))
        else:
            own_placemarks.append((name, desc_html, style, coords))

    # Build KML as string to support CDATA sections
    lines = [
        '<?xml version="1.0" encoding="UTF-8"?>',
        '<kml xmlns="http://www.opengis.net/kml/2.2">',
        '<Document>',
        '<name>Empty Spaces Montreal</name>',
        # Styles
        '<Style id="default-normal">',
        '  <IconStyle><color>ff3644DB</color><scale>1.1</scale>',
        '    <Icon><href>http://www.gstatic.com/mapspro/images/stock/503-wht-blank_maps.png</href></Icon>',
        '  </IconStyle>',
        '  <LabelStyle><scale>0.0</scale></LabelStyle>',
        '</Style>',
        '<Style id="default-highlight">',
        '  <IconStyle><color>ff3644DB</color><scale>1.1</scale>',
        '    <Icon><href>http://www.gstatic.com/mapspro/images/stock/503-wht-blank_maps.png</href></Icon>',
        '  </IconStyle>',
        '  <LabelStyle><scale>1.1</scale></LabelStyle>',
        '</Style>',
        '<StyleMap id="default">',
        '  <Pair><key>normal</key><styleUrl>#default-normal</styleUrl></Pair>',
        '  <Pair><key>highlight</key><styleUrl>#default-highlight</styleUrl></Pair>',
        '</StyleMap>',
    ]

    def add_folder(folder_name, placemarks):
        lines.append(f'<Folder>')
        lines.append(f'<name>{folder_name}</name>')
        for name, desc_html, style, coords in placemarks:
            # Escape XML special chars in name only
            safe_name = name.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            lines.append('<Placemark>')
            lines.append(f'<name>{safe_name}</name>')
            lines.append(f'<description><![CDATA[{desc_html}]]></description>')
            lines.append(f'<styleUrl>{style}</styleUrl>')
            lines.append(f'<Point><coordinates>{coords}</coordinates></Point>')
            lines.append('</Placemark>')
        lines.append('</Folder>')

    add_folder("My Photos", own_placemarks)
    add_folder("Rue Saint-Denis (Scraped)", scraped_placemarks)

    lines.append('</Document>')
    lines.append('</kml>')

    with open(output_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))

    print(f"Generated {output_path}")
    print(f"  My Photos: {len(own_placemarks)} placemarks")
    print(f"  Rue Saint-Denis (Scraped): {len(scraped_placemarks)} placemarks")
    if skipped:
        print(f"  Skipped (no coordinates): {skipped}")


if __name__ == "__main__":
    xlsx = sys.argv[1] if len(sys.argv) > 1 else "emptyspaceslist2.xlsx"
    generate_kml(xlsx)
