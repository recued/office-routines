"""Independent OOXML readers for the native snapshot checks."""
import re
from xml.etree import ElementTree as ET
from zipfile import ZipFile

P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
REL = '{http://schemas.openxmlformats.org/package/2006/relationships}'
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


def relationships(z, names, part):
    folder, base = part.rsplit('/', 1)
    path = f'{folder}/_rels/{base}.rels'
    found = {}
    if path not in names:
        return found
    for rel in ET.fromstring(z.read(path)).iter(REL + 'Relationship'):
        target = rel.get('Target')
        if target.startswith('/'):
            resolved = target.lstrip('/')
        else:
            pieces = folder.split('/')
            for piece in target.split('/'):
                if piece == '..':
                    pieces.pop()
                elif piece != '.':
                    pieces.append(piece)
            resolved = '/'.join(pieces)
        found[rel.get('Id')] = (rel.get('Type').rsplit('/', 1)[-1], resolved)
    return found


def deck_summary(file):
    """Slides in order with each shape's name, kind, text, fill, and box, the
    speaker notes, the layout's name, and the design parts in the package."""
    with ZipFile(file) as z:
        names = z.namelist()
        presentation = ET.fromstring(z.read('ppt/presentation.xml'))
        links = relationships(z, names, 'ppt/presentation.xml')
        slides = []
        for entry in presentation.iter(P + 'sldId'):
            part = links[entry.get(R + 'id')][1]
            tree = ET.fromstring(z.read(part))
            shapes = []
            for element in tree.find(P + 'cSld').find(P + 'spTree'):
                kind = element.tag.split('}')[1]
                if kind not in ('sp', 'pic'):
                    continue
                props = element.find(f'.//{P}cNvPr')
                fill = None
                frame = element.find(P + 'spPr')
                if frame is not None:
                    solid = frame.find(A + 'solidFill')
                    if solid is not None and solid.find(A + 'srgbClr') is not None:
                        fill = solid.find(A + 'srgbClr').get('val').upper()
                    elif frame.find(A + 'noFill') is not None:
                        fill = 'none'
                offset = element.find(f'.//{A}xfrm/{A}off')
                extent = element.find(f'.//{A}xfrm/{A}ext')
                box = None
                if offset is not None and extent is not None:
                    box = [int(offset.get('x')), int(offset.get('y')), int(extent.get('cx')), int(extent.get('cy'))]
                shapes.append({'id': props.get('id'), 'name': props.get('name'), 'kind': kind,
                               'text': ''.join(t.text or '' for t in element.iter(A + 't')), 'fill': fill, 'box': box})
            slide_links = relationships(z, names, part)
            notes = ''
            for kind, target in slide_links.values():
                if kind == 'notesSlide':
                    for shape in ET.fromstring(z.read(target)).iter(P + 'sp'):
                        holder = shape.find(f'.//{P}ph')
                        if holder is not None and holder.get('type') == 'body':
                            notes = ''.join(t.text or '' for t in shape.iter(A + 't'))
            layout = None
            for kind, target in slide_links.values():
                if kind == 'slideLayout':
                    layout = ET.fromstring(z.read(target)).find(P + 'cSld').get('name')
            slides.append({'layout': layout, 'notes': notes, 'shapes': shapes})
        return {'slides': slides,
                'masters': len([n for n in names if re.fullmatch(r'ppt/slideMasters/slideMaster\d+\.xml', n)]),
                'layouts': len([n for n in names if re.fullmatch(r'ppt/slideLayouts/slideLayout\d+\.xml', n)]),
                'themes': len([n for n in names if re.fullmatch(r'ppt/theme/theme\d+\.xml', n)])}


def comparable(deck):
    """A deck without shape IDs, which a slide put back from a copy may change."""
    return {**deck, 'slides': [{**slide, 'shapes': [{k: v for k, v in shape.items() if k != 'id'} for shape in slide['shapes']]}
                               for slide in deck['slides']]}


def word_summary(file):
    """Every paragraph's text, style, and runs with their bold and italic."""
    def flag(properties, tag):
        mark = properties.find(W + tag) if properties is not None else None
        return mark is not None and mark.get(W + 'val') not in ('0', 'false')

    with ZipFile(file) as z:
        body = ET.fromstring(z.read('word/document.xml')).find(W + 'body')
        paragraphs = []
        for paragraph in body.iter(W + 'p'):
            style = paragraph.find(f'{W}pPr/{W}pStyle')
            runs = []
            for run in paragraph.iter(W + 'r'):
                text = ''.join(t.text or '' for t in run.iter(W + 't'))
                if text:
                    properties = run.find(W + 'rPr')
                    bold, italic = flag(properties, 'b'), flag(properties, 'i')
                    # Word splits runs that keep one format, as around a spelling mark.
                    if runs and runs[-1][1:] == [bold, italic]:
                        runs[-1][0] += text
                    else:
                        runs.append([text, bold, italic])
            paragraphs.append({'text': ''.join(run[0] for run in runs),
                               'style': style.get(W + 'val') if style is not None else None, 'runs': runs})
        return paragraphs
