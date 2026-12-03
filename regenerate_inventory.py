#!/usr/bin/env python3
"""Export the Fabric tenant settings catalog and its public descriptions."""

import argparse
from datetime import date
from html.parser import HTMLParser
from io import BytesIO
import json
import math
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import unicodedata
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode
from urllib.request import HTTPRedirectHandler, Request, build_opener
from uuid import UUID
import xml.etree.ElementTree as ET
from zipfile import ZIP_DEFLATED, BadZipFile, ZipFile


FABRIC_RESOURCE = "https://api.fabric.microsoft.com"
API = FABRIC_RESOURCE + "/v1/admin/tenantsettings"
DOCS = "https://learn.microsoft.com/en-us/fabric/admin/tenant-settings-index"
HEADER = ("Category", "Setting Name", "Description")
SHEET = "Tenant settings"
DEFAULT_OUTPUT = "Fabric-Tenant-Settings-Regenerated.xlsx"
ORIGINAL_NAME = "Fabric-Tenant-Settings-Inventory.xlsx"
UNDOCUMENTED = "Not described in the Microsoft tenant settings index at extraction time."
DOCUMENTED_TITLE_ALIASES = {
    "users can use the power bi model context protocol server endpoints":
        "users can use the power bi model context protocol server endpoint",
}
MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
OFFICE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CONTENT_TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"


class InventoryError(Exception):
    pass


def clean(value):
    return " ".join(value.split())


def normalized(value):
    value = unicodedata.normalize("NFKC", value).casefold()
    return clean(value.translate(str.maketrans({"’": "'", "–": "-", "—": "-"})))


def title_key(value):
    return re.sub(r"\s*\((?:public )?preview\)\s*$", "", normalized(value))


def azure_token(tenant):
    az = shutil.which("az")
    if az is None:
        raise InventoryError("Azure CLI was not found on PATH.")
    command = [az, "account", "get-access-token", "--resource", FABRIC_RESOURCE,
               "--query", "accessToken", "--output", "tsv", "--only-show-errors"]
    if tenant is not None:
        command.extend(["--tenant", str(tenant)])
    result = subprocess.run(
        command, capture_output=True, text=True, timeout=60, check=False,
        env={**os.environ, "AZURE_LOGGING_ENABLE_LOG_FILE": "false"},
    )
    token = result.stdout.strip()
    if result.returncode or not token or any(char.isspace() for char in token):
        codes = sorted(set(re.findall(r"AADSTS\d+", result.stderr)))
        details = f" ({', '.join(codes)})" if codes else ""
        raise InventoryError(f"Azure CLI could not obtain a Fabric token{details}. "
                             "Sign in with az login and check tenant access.")
    return token


class NoRedirect(HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return None


def get(url, source, token=None):
    headers = {"User-Agent": "FabricTenantSettingsInventory/1.0"}
    if token is not None:
        headers.update({"Authorization": f"Bearer {token}", "Accept": "application/json"})
    try:
        with build_opener(NoRedirect()).open(Request(url, headers=headers), timeout=30) as reply:
            return reply.read()
    except HTTPError as error:
        hint = ""
        if token is not None and error.code in {401, 403}:
            hint = " Check the Fabric audience, tenant, administrator role and delegated permissions."
        elif error.code == 429:
            retry_after = error.headers.get("Retry-After", "")
            hint = f" Retry in {retry_after} seconds." if retry_after.isdecimal() else " Retry later."
        raise InventoryError(f"{source} returned HTTP {error.code}.{hint}") from None
    except (URLError, TimeoutError):
        raise InventoryError(f"Could not connect to {source}. Check HTTPS connectivity.") from None


def fabric_catalog(token):
    query = ""
    seen = set()
    while True:
        data = json.loads(get(API + query, "Fabric Admin", token))
        if not isinstance(data, dict) or not isinstance(data.get("value"), list):
            raise InventoryError("Fabric Admin returned an unexpected catalog response.")
        for item in data["value"]:
            if not isinstance(item, dict):
                raise InventoryError("Fabric Admin returned an invalid setting.")
            # Only these two display fields may reach the workbook.
            category, title = item.get("tenantSettingGroup"), item.get("title")
            if not all(isinstance(value, str) and value.strip() for value in (category, title)):
                raise InventoryError("A Fabric setting is missing its display title or category.")
            yield category, title
        continuation = data.get("continuationToken")
        if not continuation:
            return
        if not isinstance(continuation, str) or continuation in seen:
            raise InventoryError("Fabric Admin returned an invalid or repeated continuation token.")
        seen.add(continuation)
        query = "?" + urlencode({"continuationToken": continuation})


class LearnIndex(HTMLParser):
    """Capture settings from the public index's two-column tables."""

    def __init__(self):
        super().__init__()
        self.settings = {}
        self.category = ""
        self.heading = None
        self.depth = 0
        self.columns = None
        self.row = None
        self.cell = None

    def handle_starttag(self, tag, attrs):
        if tag in {"h2", "h3"} and not self.depth:
            self.heading = []
        elif tag == "table":
            self.depth += 1
            if self.depth == 1:
                self.columns = None
        elif self.depth == 1:
            if tag == "tr":
                self.row = []
            elif tag in {"th", "td"} and self.row is not None:
                self.cell = []
            elif tag in {"br", "p", "div", "li"} and self.cell is not None:
                self.cell.append(" ")

    def handle_data(self, data):
        if self.heading is not None:
            self.heading.append(data)
        if self.cell is not None and self.depth == 1:
            self.cell.append(data)

    def handle_endtag(self, tag):
        if tag in {"h2", "h3"} and self.heading is not None:
            self.category = clean("".join(self.heading))
            self.heading = None
        elif tag == "table" and self.depth:
            self.depth -= 1
        elif self.depth == 1:
            if tag in {"th", "td"} and self.cell is not None:
                self.row.append(clean("".join(self.cell)))
                self.cell = None
            elif tag in {"p", "div", "li"} and self.cell is not None:
                self.cell.append(" ")
            elif tag == "tr" and self.row is not None:
                self.capture_row(self.row)
                self.row = None

    def capture_row(self, row):
        labels = [normalized(cell) for cell in row]
        if "setting name" in labels and "description" in labels:
            self.columns = labels.index("setting name"), labels.index("description")
        elif self.columns is not None and max(self.columns) < len(row):
            name, description = (row[index] for index in self.columns)
            if name and description:
                self.settings.setdefault(title_key(name), []).append((self.category, description))

    def description(self, category, title):
        key = title_key(title)
        matches = self.settings.get(key) or self.settings.get(DOCUMENTED_TITLE_ALIASES.get(key), [])
        same_category = [description for group, description in matches
                         if normalized(group) == normalized(category)]
        if len(set(same_category)) == 1:
            return same_category[0]
        descriptions = {description for _, description in matches}
        return descriptions.pop() if len(descriptions) == 1 else UNDOCUMENTED


def read_descriptions():
    index = LearnIndex()
    index.feed(get(DOCS, "Microsoft Learn").decode("utf-8-sig"))
    index.close()
    if not index.settings:
        raise InventoryError("No tenant setting descriptions were found in Microsoft Learn.")
    return index


def ordered_rows(catalog, index):
    rows = [(category, title, index.description(category, title))
            for category, title in set(catalog)]
    if not rows:
        raise InventoryError("Fabric Admin returned no tenant settings.")
    return sorted(rows, key=lambda row: (normalized(row[0]), normalized(row[1]), row[:2]))


def xlsx_parts(rows):
    workbook = ET.Element("workbook", xmlns=MAIN_NS, attrib={"xmlns:r": OFFICE_REL})
    ET.SubElement(ET.SubElement(workbook, "bookViews"), "workbookView")
    ET.SubElement(ET.SubElement(workbook, "sheets"), "sheet",
                  {"name": SHEET, "sheetId": "1", "r:id": "rId1"})

    sheet = ET.Element("worksheet", xmlns=MAIN_NS, attrib={"xmlns:r": OFFICE_REL})
    view = ET.SubElement(ET.SubElement(sheet, "sheetViews"), "sheetView", workbookViewId="0")
    ET.SubElement(view, "pane", ySplit="1", topLeftCell="A2", activePane="bottomLeft",
                  state="frozen")
    cols = ET.SubElement(sheet, "cols")
    for column, width in enumerate((33, 72, 113), start=1):
        ET.SubElement(cols, "col", min=str(column), max=str(column), width=str(width),
                      customWidth="1")
    body = ET.SubElement(sheet, "sheetData")
    values = [HEADER, *rows, (), ("Extraction date", date.today().isoformat()),
              ("Sources", "Setting names and categories", API),
              ("Sources", "Descriptions", DOCS)]
    for number, cells in enumerate(values, start=1):
        line = ET.SubElement(body, "row", r=str(number))
        if 1 < number <= len(rows) + 1:
            wrapped = max(math.ceil(len(value) / width)
                          for value, width in zip(cells, (30, 65, 102)))
            line.set("ht", str(min(409, max(19, wrapped * 15 + 5))))
            line.set("customHeight", "1")
        for column, value in zip("ABC", cells):
            addr = f"{column}{number}"
            style = "1" if number == 1 else "3" if column == "C" and value in {API, DOCS} else "2"
            cell = ET.SubElement(line, "c", r=addr, t="inlineStr", s=style)
            content = ET.SubElement(ET.SubElement(cell, "is"), "t")
            if value != value.strip():
                content.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            content.text = value
    ET.SubElement(sheet, "autoFilter", ref=f"A1:C{len(rows) + 1}")
    links = ET.SubElement(sheet, "hyperlinks")
    for rid, row in enumerate((len(rows) + 4, len(rows) + 5), start=1):
        ET.SubElement(links, "hyperlink", ref=f"C{row}", attrib={"r:id": f"rId{rid}"})

    types = ET.Element("Types", xmlns=CONTENT_TYPES)
    for suffix, mime in (("rels", "package.relationships+xml"), ("xml", None)):
        content = f"application/vnd.openxmlformats-{mime}" if mime else "application/xml"
        ET.SubElement(types, "Default", Extension=suffix, ContentType=content)
    for part, mime in (("workbook", "sheet.main"), ("styles", "styles"),
                       ("worksheets/sheet1", "worksheet")):
        ET.SubElement(types, "Override", PartName=f"/xl/{part}.xml",
                      ContentType=f"application/vnd.openxmlformats-officedocument.spreadsheetml.{mime}+xml")

    def relationships(*entries):
        result = ET.Element("Relationships", xmlns=PACKAGE_REL)
        for rid, (kind, target) in enumerate(entries, start=1):
            rel = ET.SubElement(result, "Relationship", Id=f"rId{rid}",
                                Type=f"{OFFICE_REL}/{kind}", Target=target)
            if kind == "hyperlink":
                rel.set("TargetMode", "External")
        return result

    return {
        "[Content_Types].xml": types,
        "_rels/.rels": relationships(("officeDocument", "xl/workbook.xml")),
        "xl/workbook.xml": workbook,
        "xl/_rels/workbook.xml.rels": relationships(("worksheet", "worksheets/sheet1.xml"),
                                                  ("styles", "styles.xml")),
        "xl/worksheets/sheet1.xml": sheet,
        "xl/worksheets/_rels/sheet1.xml.rels": relationships(("hyperlink", API), ("hyperlink", DOCS)),
        "xl/styles.xml": ET.fromstring(f"""
<styleSheet xmlns="{MAIN_NS}">
  <fonts count="3">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><u/><sz val="11"/><color rgb="FF0563C1"/><name val="Calibri"/></font>
  </fonts>
  <fills count="3">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF263D52"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="4">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1">
      <alignment vertical="top" wrapText="1"/>
    </xf>
    <xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>"""),
    }


def write_workbook(path, rows):
    package = BytesIO()
    with ZipFile(package, "w", ZIP_DEFLATED) as workbook:
        for filename, element in xlsx_parts(rows).items():
            workbook.writestr(filename, ET.tostring(element, encoding="utf-8", xml_declaration=True))
    with path.open("xb") as destination:
        destination.write(package.getbuffer())


def workbook_rows(path):
    def strings(element):
        return "".join(node.text or "" for node in element.findall(".//{*}t"))

    with ZipFile(path) as workbook:
        sheet = ET.fromstring(workbook.read("xl/worksheets/sheet1.xml"))
        shared = []
        if "xl/sharedStrings.xml" in workbook.namelist():
            shared = [strings(item) for item in ET.fromstring(workbook.read("xl/sharedStrings.xml"))]
    rows = []
    for row in sheet.findall("./{*}sheetData/{*}row"):
        cells = {}
        for cell in row.findall("{*}c"):
            kind = cell.get("t")
            value = cell.findtext("{*}v", "")
            if kind == "inlineStr":
                value = strings(cell)
            elif kind == "s":
                value = shared[int(value)]
            cells[cell.get("r", "").rstrip("0123456789")] = value
        rows.append(tuple(cells.get(column, "") for column in "ABC"))
    if not rows or rows[0] != HEADER:
        raise InventoryError("The reference workbook has an unexpected first sheet layout.")
    return [row for row in rows[1:] if row[0] and row[1] and row[0] not in {"Extraction date", "Sources"}]


def compare(original, exported):
    baseline = {(category, title): description for category, title, description in original}
    actual = {(category, title): description for category, title, description in exported}
    added, removed = sorted(actual.keys() - baseline.keys()), sorted(baseline.keys() - actual.keys())
    changed = sorted(key for key in baseline.keys() & actual.keys()
                     if clean(baseline[key]) != clean(actual[key]))
    print(f"Reference: {len(original)} settings, {len({row[0] for row in original})} categories.")
    print(f"Catalog differences: {len(added)} added, {len(removed)} removed, "
          f"{len(changed)} descriptions changed (whitespace ignored).")
    for label, differences in (("Added", added), ("Removed", removed), ("Description changed", changed)):
        for category, title in differences:
            print(f"  {label}: {category} | {title}")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", type=Path, default=Path(DEFAULT_OUTPUT),
                        help="New .xlsx path. Existing files are never overwritten.")
    parser.add_argument("--tenant", type=UUID, help="Optional Azure CLI tenant ID.")
    parser.add_argument("--compare", type=Path, metavar="ORIGINAL.xlsx",
                        help="Compare the saved workbook against the reference workbook.")
    args = parser.parse_args()
    try:
        output = args.output.resolve()
        if output.suffix.lower() != ".xlsx" or output.name.casefold() == ORIGINAL_NAME.casefold():
            raise InventoryError("Choose a new .xlsx filename distinct from the original.")
        if output.exists() or not output.parent.is_dir():
            raise InventoryError("The output must be a new file in an existing directory.")
        original = workbook_rows(args.compare) if args.compare else None
        catalog = list(fabric_catalog(azure_token(args.tenant)))
        rows = ordered_rows(catalog, read_descriptions())
        write_workbook(output, rows)
        print(f"Exported {len(rows)} settings, {len({row[0] for row in rows})} categories, "
              f"{sum(row[2] == UNDOCUMENTED for row in rows)} without a matched public description.")
        print(f"Workbook: {output}")
        if original is not None:
            compare(original, workbook_rows(output))
        return 0
    except (InventoryError, OSError, subprocess.TimeoutExpired, ValueError, BadZipFile, ET.ParseError,
            KeyError, IndexError) as error:
        # Upstream errors may carry request details. Only emit our own messages or the error type.
        details = str(error) if isinstance(error, InventoryError) else type(error).__name__
        print(f"Inventory failed: {details}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
