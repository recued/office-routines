"""Read the saved Office parts needed by the benchmark's independent checks."""

import posixpath
from xml.etree import ElementTree as ET
from zipfile import ZipFile


NS = {
    "s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}


def xml(package, part):
    return ET.fromstring(package.read(part))


def related_part(package, parent, ref):
    folder, name = posixpath.split(parent)
    relationships = xml(package, posixpath.join(folder, "_rels", name + ".rels"))
    for relationship in relationships.findall("rel:Relationship", NS):
        if relationship.get("Id") == ref:
            target = relationship.attrib["Target"]
            if target.startswith("/"):
                return target.lstrip("/")
            return posixpath.normpath(posixpath.join(folder, target))
    raise ValueError(f"{parent}: missing relationship {ref}")


def texts(element, path):
    return "".join(node.text or "" for node in element.findall(path, NS))


def xlsx_rows(path, sheet="Sheet1"):
    # Check the part a user sees under the named sheet, including cell types.
    with ZipFile(path) as package:
        workbook = "xl/workbook.xml"
        matches = [s for s in xml(package, workbook).findall(".//s:sheet", NS)
                   if s.get("name") == sheet]
        if len(matches) != 1:
            raise ValueError(f"{path.name}: expected one sheet named {sheet}")
        data = xml(package, related_part(package, workbook, matches[0].attrib[f"{{{NS['r']}}}id"]))
        shared = []
        if "xl/sharedStrings.xml" in package.namelist():
            shared = [texts(item, ".//s:t") for item in xml(package, "xl/sharedStrings.xml")]
        rows = []
        for row_index, row in enumerate(data.findall("s:sheetData/s:row", NS), 1):
            if row.get("r") != str(row_index):
                raise ValueError(f"{path.name}: unexpected row position at {row_index}")
            values = []
            for column, cell in enumerate(row.findall("s:c", NS)):
                address = chr(ord("A") + column) + str(row_index)
                if cell.get("r") != address:
                    raise ValueError(f"{path.name}: expected cell {address}")
                value = cell.findtext("s:v", namespaces=NS)
                kind = cell.get("t")
                if kind == "s":
                    values.append(shared[int(value)])
                elif kind == "inlineStr":
                    values.append(texts(cell, ".//s:t"))
                elif kind == "str" and value is not None:
                    values.append(value)
                elif kind in (None, "n") and value is not None:
                    values.append(int(value))
                else:
                    raise ValueError(f"{path.name}: unexpected {kind} cell at {address}")
            rows.append(values)
        return rows


def docx_body(path):
    with ZipFile(path) as package:
        return xml(package, "word/document.xml").find("w:body", NS)


def word_rows(table):
    return [[texts(c, ".//w:t") for c in row.findall("w:tc", NS)]
            for row in table.findall("w:tr", NS)]


def docx_content(path):
    body = docx_body(path)
    paragraphs = body.findall("w:p", NS)
    styles = [p.find("w:pPr/w:pStyle", NS) for p in paragraphs]
    return (
        [texts(p, ".//w:t") for p in paragraphs],
        [word_rows(table) for table in body.findall("w:tbl", NS)],
        [s.get(f"{{{NS['w']}}}val") if s is not None else None for s in styles],
    )


def docx_table(path, caption):
    matches = []
    for i, table in enumerate(docx_body(path).findall("w:tbl", NS), 1):
        marker = table.find("w:tblPr/w:tblCaption", NS)
        if marker is not None and marker.get(f"{{{NS['w']}}}val") == caption:
            matches.append((i, word_rows(table)))
    if len(matches) != 1:
        raise ValueError(f"{path.name}: expected one table with caption {caption!r}")
    return matches[0]


def pptx_chart(path, name):
    with ZipFile(path) as package:
        presentation = "ppt/presentation.xml"
        relationship_id = f"{{{NS['r']}}}id"
        matches = []
        for i, slide_ref in enumerate(xml(package, presentation).findall("p:sldIdLst/p:sldId", NS), 1):
            slide_part = related_part(package, presentation, slide_ref.attrib[relationship_id])
            slide = xml(package, slide_part)
            for frame in slide.findall(".//p:graphicFrame", NS):
                properties = frame.find("p:nvGraphicFramePr/p:cNvPr", NS)
                chart_ref = frame.find(".//c:chart", NS)
                if properties.get("name") != name or chart_ref is None:
                    continue
                chart = xml(package, related_part(package, slide_part, chart_ref.attrib[relationship_id]))
                series = chart.find(".//c:ser", NS)
                matches.append({
                    "target": f"/slide[{i}]/chart[@id={properties.attrib['id']}]",
                    "title": texts(chart.find(".//c:title", NS), ".//a:t"),
                    "categories": [p.text for p in series.findall("c:cat//c:pt/c:v", NS)],
                    "values": [int(p.text) for p in series.findall("c:val//c:pt/c:v", NS)],
                    "slide_text": texts(slide, ".//a:t"),
                })
    if len(matches) != 1:
        raise ValueError(f"{path.name}: expected one chart named {name!r}")
    return matches[0]
