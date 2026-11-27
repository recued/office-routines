"""Synthetic saved-file fixtures based on OfficeCLI user reports."""

from collections import defaultdict
from decimal import Decimal
import hashlib
import io
import json
import posixpath
import shutil
import struct
import zlib
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

from artifacts import NS, pptx_chart, related_part, texts, xlsx_rows, xlsx_sheet, xlsx_table_range, xml
from run import CHART_NAME, add, csv_records, edit, equal, prepare, write_csv, write_xlsx
from workbook_update import saved_cells


FINANCE_SHEETS = (
    ("ОДР по направлениям", ("Показатель", "Начислено"), "Выручка", ("1200.25", "350.65")),
    ("ОДДС", ("Статья", "Сальдо"), "Денежный поток", ("340.25", "-40.14")),
    ("БАЛАНС", ("Группа", "Остаток"), "Активы", ("5600.35", "65.15")),
)
FINANCE_LABELS = ("Денежный поток", "Активы", "Выручка")
FINANCE_SHEET = "Отчёт"
FINANCE_TABLE = "FinanceTotals"
STYLED_ROWS = 32_768
INSPECTIONS = (
    ("002", "Guardrail secured", "photos/Guardrail.png"),
    ("001", "Защитная каска проверена", "photos/Каска 01.png"),
)
CONTENT_TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"
PACKAGE_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
REL_ID = f"{{{NS['r']}}}id"


def get_cells(cli, file, sheet, region):
    response = json.loads(cli.run("get", file, f"/{sheet}/{region}", "--json"))
    return {cell["path"].rsplit("/", 1)[1]: cell["text"]
            for cell in response["data"]["results"][0]["children"]}


def reference_table_update(cli, template, output, sheet, table, key_header, updates):
    region = xlsx_table_range(template, table, sheet)
    cells = get_cells(cli, template, sheet, region)
    first_row = region.split(":", 1)[0].lstrip("ABCDEFGHIJKLMNOPQRSTUVWXYZ")
    columns = {value: address.rstrip("0123456789") for address, value in cells.items()
               if address.lstrip("ABCDEFGHIJKLMNOPQRSTUVWXYZ") == first_row}
    key_column = columns[key_header]
    rows = {value: address.lstrip("ABCDEFGHIJKLMNOPQRSTUVWXYZ") for address, value in cells.items()
            if address.rstrip("0123456789") == key_column and address != key_column + first_row}
    edits = [edit(f"/{sheet}/{columns[header]}{rows[key]}", **props)
             for key, values in updates.items() for header, props in values.items()]
    shutil.copyfile(template, output)
    cli.batch(output, edits)


def prepare_finance(cli, inputs, revised):
    book = inputs / "finance.xlsx"
    cli.run("create", book)
    edits = []
    for index, (sheet, headers, key, values) in enumerate(FINANCE_SHEETS):
        if index == 0:
            edits.append(edit("/Sheet1", name=sheet))
        else:
            edits.append(add("/", "sheet", name=sheet))
        if revised and sheet == "ОДДС":
            values = ("190.15", "-40.14")
        edits.extend(edit(f"/{sheet}/{cell}", type="string", value=value) for cell, value in
                     (("A1", headers[0]), ("B1", headers[1]), ("A2", key), ("A3", key)))
        edits.extend(edit(f"/{sheet}/B{i}", type="number", value=value)
                     for i, value in enumerate(values, 2))
    cli.batch(book, edits)
    template = inputs / "dashboard-template.xlsx"
    cli.run("create", template)
    edits = [edit("/Sheet1", name=FINANCE_SHEET), edit(f"/{FINANCE_SHEET}/A1", value="Финансовый отчёт")]
    for row, values in enumerate((("Показатель", "Сумма", "Примечание"),
                                   *((key, 0, f"Сохранить: {key}") for key in FINANCE_LABELS)), 3):
        edits.extend(edit(f"/{FINANCE_SHEET}/{col}{row}", value=value, **({"numberformat": "0.00"} if col == "C" else {}))
                     for col, value in zip("BCD", values))
    edits.extend([add(f"/{FINANCE_SHEET}", "table", name=FINANCE_TABLE, range="B3:D6"),
                  edit(f"/{FINANCE_SHEET}/C9", formula="SUM(C4:C6)")])
    cli.batch(template, edits)


def reference_finance(cli, inputs, output):
    totals = defaultdict(Decimal)
    response = json.loads(cli.run("get", inputs / "finance.xlsx", "/", "--depth", 3, "--json"))
    for sheet in response["data"]["results"][0]["children"]:
        for row in sheet["children"][1:]:
            key, amount = (cell["text"] for cell in row["children"])
            totals[key] += Decimal(amount)
    updates = {key: {"Сумма": {"value": str(value), "type": "number"}} for key, value in totals.items()}
    reference_table_update(cli, inputs / "dashboard-template.xlsx", output / "dashboard.xlsx",
                           FINANCE_SHEET, FINANCE_TABLE, "Показатель", updates)


def check_finance(inputs, output, revised):
    path = output / "dashboard.xlsx"
    equal("finance table bounds", xlsx_table_range(path, FINANCE_TABLE, FINANCE_SHEET), "B3:D6")
    actual = saved_cells(path, FINANCE_SHEET)
    before = saved_cells(inputs / "dashboard-template.xlsx", FINANCE_SHEET)
    values = ("150.01" if revised else "300.11", "5665.50", "1550.90")
    changed = {"C9"}
    for row, total in enumerate(values, 4):
        address = f"C{row}"
        equal(f"finance total at {address}", actual[address], (Decimal(total), "n", before[address][2], None))
        changed.add(address)
    equal("dashboard total formula and style", actual["C9"][2:], before["C9"][2:])
    equal("dashboard preserved cells", {key: value for key, value in actual.items() if key not in changed},
          {key: value for key, value in before.items() if key not in changed})


def replace_parts(path, replacements):
    updated = path.with_suffix(".new")
    with ZipFile(path) as source, ZipFile(updated, "w", compression=ZIP_DEFLATED) as target:
        for member in source.namelist():
            if member not in replacements:
                target.writestr(member, source.read(member))
        for member, content in replacements.items():
            if callable(content):
                with target.open(member, "w") as handle:
                    content(handle)
            else:
                target.writestr(member, content)
    updated.replace(path)


def prepare_styled(cli, inputs, styled):
    path = inputs / "styled-template.xlsx"
    cli.run("create", path)
    cli.batch(path, [
        edit("/Sheet1", name="Synthetic"),
        edit("/Synthetic/A1", value="Item"), edit("/Synthetic/B1", value="Amount"),
        edit("/Synthetic/A2", type="string", value="000001"),
        edit("/Synthetic/B2", type="number", value=12),
        edit("/Synthetic/I2", value="Style sample", bold=True, italic=True),
        add("/Synthetic", "table", name="Editable", range="A1:B2"),
    ])
    with ZipFile(path) as package:
        part = xlsx_sheet(package, "Synthetic")
        sheet = xml(package, part)
        style = sheet.find(".//s:c[@r='I2']", NS).attrib["s"]
        table = sheet.find("s:tableParts/s:tablePart", NS).attrib[REL_ID]

    def write_sheet(handle):
        handle.write((f'<worksheet xmlns="{NS["s"]}" xmlns:r="{NS["r"]}">'
                      f'<dimension ref="A1:{"X" if styled else "H"}{STYLED_ROWS}"/><sheetData>'
                      '<row r="1"><c r="A1" t="inlineStr"><is><t>Item</t></is></c>'
                      '<c r="B1" t="inlineStr"><is><t>Amount</t></is></c></row>').encode())
        for row in range(2, STYLED_ROWS + 1):
            values = [f'<c r="{column}{row}"><v>{(row * 17 + i * 113) % 100003}</v></c>'
                      for i, column in enumerate("ABCDEFGH")]
            if row == 2:
                values[:2] = ['<c r="A2" t="inlineStr"><is><t>000001</t></is></c>', '<c r="B2"><v>12</v></c>']
            if styled:
                values += [f'<c r="{column}{row}" s="{style}"/>' for column in "IJKLMNOPQRSTUVWX"]
            handle.write((f'<row r="{row}">' + "".join(values) + '</row>').encode())
        handle.write((f'</sheetData><tableParts count="1"><tablePart r:id="{table}"/>'
                      '</tableParts></worksheet>').encode())

    replace_parts(path, {part: write_sheet})
    write_csv(inputs / "patch.csv", ("item", "amount"), [("000001", 42)])
    return styled_sheet_signature(path)


def styled_sheet_signature(path):
    signature = hashlib.sha256()
    blanks = 0
    changed = None
    with ZipFile(path) as package:
        styles = xml(package, "xl/styles.xml")
        style_ids = set()
        with package.open(xlsx_sheet(package, "Synthetic")) as part:
            for _, node in ET.iterparse(part, events=("end",)):
                if node.tag != f"{{{NS['s']}}}row":
                    continue
                for cell in node.findall("s:c", NS):
                    addr = cell.attrib["r"]
                    value = cell.findtext("s:v", namespaces=NS)
                    kind = cell.get("t", "n")
                    if kind == "inlineStr":
                        value = texts(cell, ".//s:t")
                    style = int(cell.get("s", "0"))
                    formula = cell.findtext("s:f", namespaces=NS)
                    if addr == "B2":
                        changed = value, kind, style, formula
                        continue
                    if style:
                        style_ids.add(style)
                        blanks += value is None
                    signature.update(repr((addr, value, kind, style, formula)).encode())
                node.clear()
        formats = styles.find("s:cellXfs", NS)
        definitions = [ET.tostring(formats[i]) for i in sorted(style_ids)]
    return signature.hexdigest(), blanks, definitions, changed


def reference_styled(cli, inputs, output):
    row, = csv_records(inputs / "patch.csv")
    reference_table_update(cli, inputs / "styled-template.xlsx", output / "patched.xlsx",
                           "Synthetic", "Editable", "Item",
                           {row["item"]: {"Amount": {"type": "number", "value": row["amount"]}}})


def check_styled(output, before, styled):
    path = output / "patched.xlsx"
    equal("editable table bounds", xlsx_table_range(path, "Editable", "Synthetic"), "A1:B2")
    signature, blanks, definitions, changed = styled_sheet_signature(path)
    equal("preserved worksheet cells and styles", (signature, blanks, definitions), before[:3])
    equal("styled blank count", blanks, (STYLED_ROWS - 1) * 16 if styled else 0)
    equal("saved one-cell update", changed, ("42", "n", before[3][2], None))


def prepare_chart(cli, inputs, fixture):
    prepare(cli, "refresh-report", fixture, inputs)
    path = inputs / "report.pptx"
    info = pptx_chart(path, CHART_NAME, include_part=True)
    chart_part = info["part"]
    workbook = inputs.parent / "embedded.xlsx"
    write_xlsx(cli, workbook, [("Region", "Outstanding"), *zip(info["categories"], info["values"])])
    with ZipFile(path) as deck:
        chart = xml(deck, chart_part)
        types = xml(deck, "[Content_Types].xml")
    series = chart.find(".//c:ser", NS)
    for parent, literal, tag, cell in (("cat", "strLit", "str", "A"), ("val", "numLit", "num", "B")):
        branch = series.find(f"c:{parent}", NS)
        cache = branch.find(f"c:{literal}", NS)
        branch.remove(cache)
        reference = ET.SubElement(branch, f"{{{NS['c']}}}{tag}Ref")
        ET.SubElement(reference, f"{{{NS['c']}}}f").text = f"Sheet1!${cell}$2:${cell}${len(info['values']) + 1}"
        cache.tag = f"{{{NS['c']}}}{tag}Cache"
        reference.append(cache)
    ET.SubElement(chart, f"{{{NS['c']}}}externalData", {REL_ID: "rId1"})
    embedded = "ppt/embeddings/report-data.xlsx"
    chart_folder, chart_name = posixpath.split(chart_part)
    relationships = ET.Element(f"{{{PACKAGE_REL}}}Relationships")
    ET.SubElement(relationships, f"{{{PACKAGE_REL}}}Relationship", {
        "Id": "rId1", "Type": NS["r"] + "/package", "Target": posixpath.relpath(embedded, chart_folder),
    })
    ET.SubElement(types, f"{{{CONTENT_TYPES}}}Default", {
        "Extension": "xlsx", "ContentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    })
    ET.register_namespace("", CONTENT_TYPES)
    types_xml = ET.tostring(types)
    ET.register_namespace("", PACKAGE_REL)
    relationships_xml = ET.tostring(relationships)
    replace_parts(path, {
        "[Content_Types].xml": types_xml,
        chart_part: ET.tostring(chart),
        posixpath.join(chart_folder, "_rels", chart_name + ".rels"): relationships_xml,
        embedded: workbook.read_bytes(),
    })


def check_chart(output, fixture):
    path = output / "report.pptx"
    part = pptx_chart(path, CHART_NAME, include_part=True)["part"]
    with ZipFile(path) as package:
        chart = xml(package, part)
        reference = chart.find("c:externalData", NS).attrib[REL_ID]
        related = related_part(package, part, reference)
        workbook = io.BytesIO(package.read(related))
    last = len(fixture["expected_values"]) + 1
    series = chart.find(".//c:ser", NS)
    equal("chart category range", series.findtext("c:cat/c:strRef/c:f", namespaces=NS), f"Sheet1!$A$2:$A${last}")
    equal("chart value range", series.findtext("c:val/c:numRef/c:f", namespaces=NS), f"Sheet1!$B$2:$B${last}")
    expected = [["Region", "Outstanding"], *[list(pair) for pair in
               zip(fixture["chart_regions"], fixture["expected_values"])]]
    equal("PowerPoint Edit Data workbook", xlsx_rows(workbook), expected)


def png_pixel(r, g, b):
    def chunk(tag, data):
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data))
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(bytes((0, r, g, b)))) + chunk(b"IEND", b""))


def prepare_inspections(cli, inputs, revised):
    (inputs / "photos").mkdir()
    write_csv(inputs / "inspections.csv", ("id", "finding", "photo"), INSPECTIONS)
    for (_, _, path), color in zip(INSPECTIONS, [(47, 110, 29), (242, 135 if revised else 179, 40)]):
        (inputs / path).write_bytes(png_pixel(*color))
    path = inputs / "inspection-template.xlsx"
    write_xlsx(cli, path, [["Inspection", "Finding", "Photo", "Missing photo"],
                          ["001", "Pending", "", ""], ["002", "Pending", "", ""]], table="InspectionLog")
    changes = [
        edit("/Sheet1/D2", formula="ISBLANK(C2)"),
        edit("/Sheet1/D3", formula="ISBLANK(C3)"),
        edit("/Sheet1/A5", value="Safety review checklist"),
    ]
    if revised:
        previous_photo = inputs / "photos" / "previous.png"
        previous_photo.write_bytes(png_pixel(242, 179, 40))
        changes.append(edit("/Sheet1/C2", image=str(previous_photo)))
    cli.batch(path, changes)


def reference_inspections(cli, inputs, output):
    updates = {row["id"]: {
        "Finding": {"type": "string", "value": row["finding"]},
        "Photo": {"image": str(inputs / row["photo"])},
    } for row in csv_records(inputs / "inspections.csv")}
    reference_table_update(cli, inputs / "inspection-template.xlsx", output / "inspection-log.xlsx",
                           "Sheet1", "InspectionLog", "Inspection", updates)


def workbook_part(package, kind):
    workbook = "xl/workbook.xml"
    links = xml(package, "xl/_rels/workbook.xml.rels")
    link, = [item for item in links if item.attrib["Type"].endswith("/" + kind)]
    return related_part(package, workbook, link.attrib["Id"])


def check_inspections(inputs, output):
    path = output / "inspection-log.xlsx"
    equal("inspection log bounds", xlsx_table_range(path, "InspectionLog"), "A1:D3")
    actual = saved_cells(path)
    before = saved_cells(inputs / "inspection-template.xlsx")
    uncached_formulas = []
    with ZipFile(path) as package:
        sheet = xml(package, xlsx_sheet(package, "Sheet1"))
        calc = xml(package, "xl/workbook.xml").find("s:calcPr", NS)
        metadata = xml(package, workbook_part(package, "sheetMetadata"))
        future, = [node for node in metadata.findall("s:futureMetadata", NS) if node.get("name") == "XLRICHVALUE"]
        records = metadata.find("s:valueMetadata", NS)
        value_data = xml(package, workbook_part(package, "rdRichValue"))
        structures = xml(package, workbook_part(package, "rdRichValueStructure"))
        relations = workbook_part(package, "richValueRel")
        image_relations = xml(package, relations)
        changed = set()
        for row, (key, finding, photo) in enumerate(sorted(INSPECTIONS), 2):
            equal("keyed finding", (actual[f"A{row}"][0], actual[f"B{row}"][0]), (key, finding))
            photo_cell = sheet.find(f".//s:c[@r='C{row}']", NS)
            equal("photo is an image-valued cell", photo_cell.attrib["t"], "e")
            vm = int(photo_cell.attrib["vm"])
            rc = records[vm-1].find("s:rc", NS)
            equal("cell metadata kind", metadata.find("s:metadataTypes", NS)[int(rc.attrib["t"])-1].get("name"),
                  "XLRICHVALUE")
            rich = future[int(rc.attrib["v"])].find(".//{*}rvb")
            value = value_data[int(rich.attrib["i"])]
            structure = structures[int(value.attrib["s"])]
            equal("rich value type", structure.attrib["t"], "_localImage")
            slot = next(i for i, field in enumerate(structure) if field.attrib["n"] == "_rvRel:LocalImageIdentifier")
            ref = image_relations[int(value[slot].text)].attrib[REL_ID]
            equal("embedded photo bytes", package.read(related_part(package, relations, ref)), (inputs / photo).read_bytes())
            equal("inspection validation formula", actual[f"D{row}"][3], f"ISBLANK(C{row})")
            cache_value = actual[f"D{row}"][:2]
            if cache_value[0] is None:
                equal("uncached validation requests recalculation", calc is not None and
                      calc.get("fullCalcOnLoad") in ("1", "true"), True)
                uncached_formulas.append(f"D{row}")
            else:
                equal("cached validation formula result", cache_value, (False, "b"))
            changed.update((f"B{row}", f"C{row}", f"D{row}"))
    equal("unrelated inspection workbook cells", {key: value for key, value in actual.items() if key not in changed},
          {key: value for key, value in before.items() if key not in changed})
    return {"uncached_validation_formulas": uncached_formulas}
