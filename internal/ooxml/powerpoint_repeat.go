package ooxml

import (
	"archive/zip"
	"bytes"
	"cmp"
	"context"
	"crypto/rand"
	"crypto/sha256"
	"encoding/binary"
	"encoding/xml"
	"errors"
	"fmt"
	"io"
	"os"
	"path"
	"slices"
	"strconv"
	"strings"

	"officeroutines/internal/staging"
)

const (
	powerPoint2010NS     = "http://schemas.microsoft.com/office/powerpoint/2010/main"
	drawing2014NS        = "http://schemas.microsoft.com/office/drawing/2014/main"
	packageLinksNS       = "http://schemas.openxmlformats.org/package/2006/relationships"
	contentTypesNS       = "http://schemas.openxmlformats.org/package/2006/content-types"
	contentTypesPart     = "[Content_Types].xml"
	presentationMimeBase = "application/vnd.openxmlformats-officedocument.presentationml."
	lastSlideID          = uint32(2147483647)
)

type RepeatedSlide struct {
	text                             *NamedText
	slides                           []slideReference
	index                            int
	maxID                            uint32
	slideEnd, sectionEnd             int64
	relsEnd, typesEnd                int64
	relIDs                           map[string]bool
	links, notesLinks                packageLinks
	notes                            string
	slideIdentities, notesIdentities []identityEdit
}

type identityEdit struct {
	start, end int64
	tag        xml.StartElement
	attribute  string
}

type RepeatResult struct {
	Rows, Slides int
	Sample       []TextChange
}

func OpenRepeatedSlide(ctx context.Context, source string, slideID uint32) (*RepeatedSlide, error) {
	doc, err := open(source)
	if err != nil {
		return nil, err
	}
	repeat, err := doc.planRepeat(ctx, slideID)
	if err != nil {
		return nil, errors.Join(err, doc.file.Close())
	}
	return repeat, nil
}

func (repeat *RepeatedSlide) Close() error { return repeat.text.Close() }

func (doc *document) planRepeat(ctx context.Context, id uint32) (*RepeatedSlide, error) {
	doc.decodeLimit = staging.RecordBytes
	slides, err := doc.presentationSlides()
	if err != nil {
		return nil, err
	}
	result := &RepeatedSlide{slides: slides, index: -1}
	ids, parts := make(map[uint32]bool), make(map[string]bool)
	for index, slide := range slides {
		if slide.id < 256 || slide.id > lastSlideID || ids[slide.id] || parts[slide.part] {
			return nil, fmt.Errorf("the presentation needs distinct slide IDs and slide parts")
		}
		ids[slide.id], parts[slide.part] = true, true
		result.maxID = max(result.maxID, slide.id)
		if slide.id == id {
			result.index = index
		}
	}
	if result.index < 0 {
		return nil, fmt.Errorf("choose an existing slide to repeat")
	}
	template := slides[result.index]
	_, root, err := readOfficeTextXML(doc.parts[presentationPart])
	if err != nil {
		return nil, err
	}
	if list := root.child(presentationNS, "sldIdLst"); list != nil {
		for _, entry := range list.children {
			if entry.element.Name == (xml.Name{Space: presentationNS, Local: "sldId"}) &&
				attribute(entry.element, officeRelationshipNS, "id") == template.rel {
				result.slideEnd = entry.end
				break
			}
		}
	}
	if result.slideEnd == 0 {
		return nil, fmt.Errorf("the template slide has no entry in the presentation order")
	}
	source := template.part
	text, slide, err := doc.slideText(source)
	if err != nil {
		return nil, err
	}
	result.text = text
	result.slideIdentities, err = doc.slideCreationIDs(source, slide)
	if err != nil {
		return nil, err
	}
	for _, list := range officeNodes(root, powerPoint2010NS, "sectionLst") {
		for _, entry := range officeNodes(list, powerPoint2010NS, "sldId") {
			if attribute(entry.element, "", "id") == strconv.FormatUint(uint64(id), 10) {
				if result.sectionEnd != 0 {
					return nil, fmt.Errorf("the template slide belongs to multiple sections")
				}
				result.sectionEnd = entry.end
			}
		}
		if result.sectionEnd == 0 {
			return nil, fmt.Errorf("the template slide has no entry in the presentation's sections")
		}
	}
	_, relRoot, err := readOfficeTextXML(doc.parts[relationshipPart(presentationPart)])
	if err != nil {
		return nil, err
	}
	_, typeRoot, err := readOfficeTextXML(doc.parts[contentTypesPart])
	if err != nil {
		return nil, err
	}
	if relRoot.element.Name != (xml.Name{Space: packageLinksNS, Local: "Relationships"}) ||
		typeRoot.element.Name != (xml.Name{Space: contentTypesNS, Local: "Types"}) ||
		relRoot.closeStart == relRoot.end || typeRoot.closeStart == typeRoot.end {
		return nil, fmt.Errorf("the presentation needs standard package relationships and content types")
	}
	result.relsEnd, result.typesEnd = relRoot.closeStart, typeRoot.closeStart
	result.relIDs = make(map[string]bool)
	for _, link := range relRoot.children {
		result.relIDs[attribute(link.element, "", "Id")] = true
	}
	result.links, err = doc.cloneSlideLinks(source, false)
	if err != nil {
		return nil, err
	}
	for _, link := range result.links.Items {
		if link.Kind == officeRelationshipNS+"/notesSlide" {
			result.notes = link.localTarget(source)
		}
	}
	if result.notes != "" {
		result.notesLinks, err = doc.cloneSlideLinks(result.notes, true)
		if err != nil {
			return nil, err
		}
		for _, link := range result.notesLinks.Items {
			if link.Kind == officeRelationshipNS+"/slide" && link.localTarget(result.notes) != source {
				return nil, fmt.Errorf("the template slide's notes belong to a different slide")
			}
		}
		_, notesRoot, err := readOfficeTextXML(doc.parts[result.notes])
		if err != nil {
			return nil, err
		}
		result.notesIdentities, err = doc.slideCreationIDs(result.notes, notesRoot)
		if err != nil {
			return nil, err
		}
	}
	return result, ctx.Err()
}

func officeNodes(root *officeXMLNode, space, local string) []*officeXMLNode {
	var nodes []*officeXMLNode
	var visit func(*officeXMLNode)
	visit = func(node *officeXMLNode) {
		if node.element.Name == (xml.Name{Space: space, Local: local}) {
			nodes = append(nodes, node)
		}
		for _, child := range node.children {
			visit(child)
		}
	}
	visit(root)
	return nodes
}

func (doc *document) slideCreationIDs(part string, root *officeXMLNode) ([]identityEdit, error) {
	slideIDs := officeNodes(root, powerPoint2010NS, "creationId")
	shapeIDs := officeNodes(root, drawing2014NS, "creationId")
	if len(slideIDs)+len(shapeIDs) == 0 {
		return nil, nil
	}
	reader, err := doc.parts[part].Open()
	if err != nil {
		return nil, err
	}
	defer reader.Close()
	body, err := io.ReadAll(io.LimitReader(reader, staging.RecordBytes+1))
	if err != nil {
		return nil, err
	}
	result := make([]identityEdit, 0, len(slideIDs)+len(shapeIDs))
	for _, node := range append(slideIDs, shapeIDs...) {
		token, err := xml.NewDecoder(bytes.NewReader(body[node.start:node.tagEnd])).RawToken()
		if err != nil {
			return nil, err
		}
		tag, ok := token.(xml.StartElement)
		if !ok || len(node.children) != 0 {
			return nil, fmt.Errorf("the slide has an unsupported creation ID element")
		}
		key := "id"
		if node.element.Name.Space == powerPoint2010NS {
			key = "val"
		}
		result = append(result, identityEdit{start: node.start, end: node.end, tag: tag, attribute: key})
	}
	return result, nil
}

func (doc *document) cloneSlideLinks(part string, notes bool) (packageLinks, error) {
	var links packageLinks
	if err := doc.decode(relationshipPart(part), &links); err != nil {
		return links, err
	}
	if links.XMLName != (xml.Name{Space: packageLinksNS, Local: "Relationships"}) {
		return links, fmt.Errorf("invalid slide relationships in %s", part)
	}
	counts := make(map[string]int)
	ids := make(map[string]bool)
	for _, link := range links.Items {
		kind, officeType := strings.CutPrefix(link.Kind, officeRelationshipNS+"/")
		if link.ID == "" || ids[link.ID] || link.Target == "" {
			return links, fmt.Errorf("invalid or repeated slide relationship in %s", part)
		}
		ids[link.ID] = true
		counts[kind]++
		switch {
		case officeType && (kind == "hyperlink" || kind == "image" || kind == "slide"):
		case officeType && !notes && (kind == "slideLayout" || kind == "notesSlide"):
		case officeType && notes && kind == "notesMaster":
		default:
			return links, fmt.Errorf("choose a template slide with static content. Repeating %q objects is unsupported", path.Base(link.Kind))
		}
		if link.Mode == "External" && (kind == "hyperlink" || kind == "image") {
			continue
		}
		if link.Mode == "External" || doc.parts[link.localTarget(part)] == nil {
			return links, fmt.Errorf("missing internal target for %s relationship in %s", kind, part)
		}
	}
	if (!notes && (counts["slideLayout"] != 1 || counts["notesSlide"] > 1)) ||
		(notes && (counts["slide"] != 1 || counts["notesMaster"] != 1)) {
		return links, fmt.Errorf("the template slide needs a valid layout and notes links")
	}
	return links, nil
}

type repeatedSlide struct {
	slideReference
	notes  string
	digest [32]byte
}

// Build processes source rows in order. An empty destination previews every
// row and returns the first slide's mapping without creating a file.
func (repeat *RepeatedSlide) Build(ctx context.Context, destination string, rows func(func([]TextEdit) error) error) (result RepeatResult, err error) {
	var file *os.File
	var archive *zip.Writer
	if destination != "" {
		file, err = os.OpenFile(destination, os.O_CREATE|os.O_EXCL|os.O_WRONLY, 0o600)
		if err != nil {
			return result, err
		}
		archive = zip.NewWriter(file)
	}

	template := repeat.slides[repeat.index]
	doc := repeat.text.doc
	var written []repeatedSlide
	usedParts := make(map[string]bool)
	relNumber, slideNumber, notesNumber := 1, 1, 1
	var names []string
	err = rows(func(edits []TextEdit) error {
		if err := ctx.Err(); err != nil {
			return err
		}
		if uint64(result.Rows) > uint64(lastSlideID-repeat.maxID) {
			return fmt.Errorf("the presentation ran out of slide IDs")
		}
		changes, err := repeat.text.Preview(edits)
		if err != nil {
			return err
		}
		if result.Rows == 0 {
			result.Sample = changes
			for _, change := range changes {
				names = append(names, change.Target)
			}
		}
		if len(names) != len(changes) {
			return fmt.Errorf("each repeated slide needs the same mapped fields")
		}
		values := make([]string, len(changes))
		for i, change := range changes {
			if names[i] != change.Target {
				return fmt.Errorf("each repeated slide needs the same mapped fields")
			}
			values[i] = change.After
		}
		if archive != nil {
			output := repeatedSlide{slideReference: template, notes: repeat.notes, digest: digestSlideText(values)}
			patches := repeat.text.edits(changes)[template.part]
			if result.Rows > 0 {
				output.id = repeat.maxID + uint32(result.Rows)
				output.part = doc.newSlidePart(template.part, "slide", &slideNumber, usedParts)
				for {
					output.rel = "rIdOfficeRoutines" + strconv.Itoa(relNumber)
					relNumber++
					if !repeat.relIDs[output.rel] {
						break
					}
				}
				patches = append(patches, freshIdentities(repeat.slideIdentities)...)
				slices.SortFunc(patches, func(a, b xmlEdit) int { return cmp.Compare(a.start, b.start) })
				if repeat.notes != "" {
					output.notes = doc.newSlidePart(repeat.notes, "notesSlide", &notesNumber, usedParts)
				}
				if err := repeat.writeSlideLinks(ctx, archive, output); err != nil {
					return err
				}
			}
			if err := writeOfficePart(ctx, archive, doc.parts[template.part], output.part, patches); err != nil {
				return err
			}
			written = append(written, output)
		}
		result.Rows++
		return nil
	})
	if err == nil {
		if result.Rows == 0 {
			err = fmt.Errorf("the selected source has no data rows")
		} else {
			result.Slides = len(repeat.slides) - 1 + result.Rows
		}
	}
	if archive == nil {
		return result, err
	}
	if err == nil {
		err = writeOfficeParts(ctx, archive, doc, repeat.presentationEdits(written[1:]), map[string]bool{template.part: true})
	}
	if err := errors.Join(err, archive.Close(), file.Close()); err != nil {
		return result, err
	}
	return result, repeat.verify(ctx, destination, written, names)
}

func digestSlideText(values []string) [32]byte {
	return sha256.Sum256([]byte(strings.Join(values, "\x00")))
}

func (doc *document) newSlidePart(from, prefix string, sequence *int, used map[string]bool) string {
	for {
		name := path.Join(path.Dir(from), prefix+strconv.Itoa(*sequence)+".xml")
		*sequence = *sequence + 1
		if doc.parts[name] == nil && doc.parts[relationshipPart(name)] == nil && !used[name] {
			used[name] = true
			return name
		}
	}
}

func freshIdentities(identities []identityEdit) []xmlEdit {
	var edits []xmlEdit
	for _, identity := range identities {
		var value [16]byte
		rand.Read(value[:])
		value[6] = value[6]&0x0f | 0x40
		value[8] = value[8]&0x3f | 0x80
		id := fmt.Sprintf("{%X-%X-%X-%X-%X}", value[:4], value[4:6], value[6:8], value[8:10], value[10:])
		if identity.attribute == "val" {
			id = strconv.FormatUint(uint64(binary.LittleEndian.Uint32(value[:4])), 10)
		}
		tag := identity.tag.Copy()
		setXMLAttribute(&tag, identity.attribute, id)
		edits = append(edits, xmlEdit{identity.start, identity.end, xmlTag(tag, true)})
	}
	slices.SortFunc(edits, func(a, b xmlEdit) int { return cmp.Compare(a.start, b.start) })
	return edits
}

func (repeat *RepeatedSlide) writeSlideLinks(ctx context.Context, archive *zip.Writer, output repeatedSlide) error {
	links := repeat.links
	links.Items = slices.Clone(links.Items)
	for i, link := range links.Items {
		if link.Kind == officeRelationshipNS+"/notesSlide" {
			links.Items[i].Target = "/" + output.notes
		}
	}
	if err := writePackageLinks(archive, output.part, links); err != nil {
		return err
	}
	if output.notes == "" {
		return nil
	}
	notes := repeat.notesLinks
	notes.Items = slices.Clone(notes.Items)
	for i, link := range notes.Items {
		if link.Kind == officeRelationshipNS+"/slide" {
			notes.Items[i].Target = "/" + output.part
		}
	}
	if err := writePackageLinks(archive, output.notes, notes); err != nil {
		return err
	}
	return writeOfficePart(ctx, archive, repeat.text.doc.parts[repeat.notes], output.notes, freshIdentities(repeat.notesIdentities))
}

func writePackageLinks(archive *zip.Writer, owner string, links packageLinks) error {
	writer, err := archive.Create(relationshipPart(owner))
	if err != nil {
		return err
	}
	return xml.NewEncoder(writer).Encode(links)
}

func (repeat *RepeatedSlide) presentationEdits(additions []repeatedSlide) map[string][]xmlEdit {
	if len(additions) == 0 {
		return nil
	}
	var slideIDs, sectionIDs, links, types strings.Builder
	for _, slide := range additions {
		id := strconv.FormatUint(uint64(slide.id), 10)
		fmt.Fprintf(&slideIDs, `<sldId xmlns="%s" xmlns:r="%s" id="%s" r:id="%s"/>`, presentationNS, officeRelationshipNS, id, slide.rel)
		fmt.Fprintf(&sectionIDs, `<sldId xmlns="%s" id="%s"/>`, powerPoint2010NS, id)
		links.WriteString(packageTag(packageLinksNS, "Relationship", "Id", slide.rel, "Type", officeRelationshipNS+"/slide", "Target", "/"+slide.part))
		types.WriteString(packageTag(contentTypesNS, "Override", "PartName", "/"+slide.part, "ContentType", presentationMimeBase+"slide+xml"))
		if slide.notes != "" {
			types.WriteString(packageTag(contentTypesNS, "Override", "PartName", "/"+slide.notes, "ContentType", presentationMimeBase+"notesSlide+xml"))
		}
	}
	position := repeat.slideEnd
	presentationEdits := []xmlEdit{{position, position, slideIDs.String()}}
	if repeat.sectionEnd != 0 {
		presentationEdits = append(presentationEdits, xmlEdit{repeat.sectionEnd, repeat.sectionEnd, sectionIDs.String()})
	}
	slices.SortFunc(presentationEdits, func(a, b xmlEdit) int { return cmp.Compare(a.start, b.start) })
	return map[string][]xmlEdit{
		presentationPart:                   presentationEdits,
		relationshipPart(presentationPart): {{repeat.relsEnd, repeat.relsEnd, links.String()}},
		contentTypesPart:                   {{repeat.typesEnd, repeat.typesEnd, types.String()}},
	}
}

func packageTag(namespace, name string, pairs ...string) string {
	element := xml.StartElement{Name: xml.Name{Local: name}, Attr: []xml.Attr{{Name: xml.Name{Local: "xmlns"}, Value: namespace}}}
	for i := 0; i < len(pairs); i += 2 {
		element.Attr = append(element.Attr, xml.Attr{Name: xml.Name{Local: pairs[i]}, Value: pairs[i+1]})
	}
	return xmlTag(element, true)
}

func (repeat *RepeatedSlide) verify(ctx context.Context, destination string, generated []repeatedSlide, fields []string) error {
	doc, err := open(destination)
	if err != nil {
		return err
	}
	defer doc.file.Close()
	slides, err := doc.presentationSlides()
	if err != nil {
		return err
	}
	if len(slides) != len(repeat.slides)+len(generated)-1 {
		return fmt.Errorf("the saved deck has the wrong slide count")
	}
	for index, actual := range slides {
		if err := ctx.Err(); err != nil {
			return err
		}
		var expected slideReference
		switch {
		case index < repeat.index:
			expected = repeat.slides[index]
		case index >= repeat.index+len(generated):
			expected = repeat.slides[index-len(generated)+1]
		default:
			generatedSlide := generated[index-repeat.index]
			expected = generatedSlide.slideReference
			text, _, err := doc.slideText(actual.part)
			if err != nil {
				return err
			}
			values := make([]string, len(fields))
			for f, name := range fields {
				field, err := text.field(name)
				if err != nil {
					return err
				}
				values[f] = field.value
			}
			if digestSlideText(values) != generatedSlide.digest {
				return fmt.Errorf("the saved text on generated slide %d differs from the input", index+1)
			}
			if generatedSlide.notes != "" {
				if err := verifyRepeatedNotes(doc, actual.part, generatedSlide.notes); err != nil {
					return err
				}
			}
		}
		if actual.id != expected.id || actual.rel != expected.rel || actual.part != expected.part {
			return fmt.Errorf("the saved deck's slide order differs at slide %d", index+1)
		}
	}
	return nil
}

func verifyRepeatedNotes(doc *document, slidePart, notesPart string) error {
	slideLinks, err := doc.relationships(slidePart)
	if err != nil {
		return err
	}
	notesLinks, err := doc.relationships(notesPart)
	if err != nil {
		return err
	}
	hasNotes := false
	for _, link := range slideLinks {
		hasNotes = hasNotes || (link.kind == officeRelationshipNS+"/notesSlide" && link.part == notesPart)
	}
	for _, link := range notesLinks {
		if hasNotes && link.kind == officeRelationshipNS+"/slide" && link.part == slidePart {
			return nil
		}
	}
	return fmt.Errorf("the saved slide's notes are linked to the wrong slide")
}
