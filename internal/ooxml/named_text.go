package ooxml

import (
	"archive/zip"
	"bytes"
	"context"
	"encoding/xml"
	"errors"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"slices"
	"strings"
	"unicode/utf8"

	"officeroutines/internal/staging"
)

type App string

const (
	Excel     App = "excel"
	WordApp   App = "word"
	SlidesApp App = "powerpoint"
)

// AppFor reports the app that opens a file, by its extension.
func AppFor(file string) (App, bool) {
	extension := strings.ToLower(filepath.Ext(file))
	for _, app := range []App{Excel, WordApp, SlidesApp} {
		if app.Extension() == extension {
			return app, true
		}
	}
	return "", false
}

func (app App) Extension() string {
	switch app {
	case Excel:
		return ".xlsx"
	case WordApp:
		return ".docx"
	case SlidesApp:
		return ".pptx"
	}
	return ""
}

type TextEdit struct {
	Target string `json:"target"`
	Value  string `json:"value"`
}

type TextChange struct {
	Target string `json:"target"`
	Before string `json:"before"`
	After  string `json:"after"`
}

const MaxTextTargets = 64

func ValidOfficeText(value string) bool {
	if len(value) > 4096 || !utf8.ValidString(value) {
		return false
	}
	for _, r := range value {
		if r < 32 || r == 0xfffe || r == 0xffff {
			return false
		}
	}
	return true
}

type NamedText struct {
	doc    *document
	fields map[string][]namedField
	slides []SlideTextFields
}

type SlideTextFields struct {
	ID     uint32   `json:"id"`
	Number int      `json:"number"`
	Title  string   `json:"title"`
	Fields []string `json:"fields"`
}

type namedField struct {
	part        string
	value       string
	slots       []textSlot
	placeholder *xmlEdit
}

type textSlot struct {
	start, end int64
	tag        xml.StartElement
}

// OpenNamedText reads the body of a Word file or the top-level shapes of a
// presentation. The original archive remains open while copies are staged.
func OpenNamedText(ctx context.Context, path string, app App) (*NamedText, error) {
	if app != WordApp && app != SlidesApp {
		return nil, fmt.Errorf("choose Word or PowerPoint for named text")
	}
	if !strings.HasSuffix(strings.ToLower(path), app.Extension()) {
		return nil, fmt.Errorf("%s requires a %s file", app, app.Extension())
	}
	info, err := os.Stat(path)
	if err != nil {
		return nil, err
	}
	if !info.Mode().IsRegular() {
		return nil, fmt.Errorf("choose a regular Office file")
	}
	doc, err := open(path)
	if err != nil {
		return nil, err
	}
	doc.decodeLimit = staging.RecordBytes
	result := &NamedText{doc: doc, fields: make(map[string][]namedField)}
	if err := result.read(ctx, app); err != nil {
		return nil, errors.Join(err, doc.file.Close())
	}
	return result, nil
}

func (text *NamedText) Close() error { return text.doc.file.Close() }

func (text *NamedText) SlideFields() []SlideTextFields { return text.slides }

func (text *NamedText) Fields() []string {
	names := []string{}
	for name, fields := range text.fields {
		if len(fields) == 1 && len(fields[0].slots) > 0 {
			names = append(names, name)
		}
	}
	slices.Sort(names)
	return names
}

func (text *NamedText) field(name string) (namedField, error) {
	fields := text.fields[name]
	if len(fields) != 1 {
		return namedField{}, fmt.Errorf("text target %q must occur exactly once in the file", name)
	}
	if len(fields[0].slots) == 0 {
		return namedField{}, fmt.Errorf("text target %q needs editable single-paragraph plain text", name)
	}
	return fields[0], nil
}

func (text *NamedText) Preview(edits []TextEdit) ([]TextChange, error) {
	if len(edits) == 0 || len(edits) > MaxTextTargets {
		return nil, fmt.Errorf("choose from 1 to %d text targets", MaxTextTargets)
	}
	seen := make(map[string]bool)
	changes := make([]TextChange, 0, len(edits))
	for _, edit := range edits {
		if seen[edit.Target] || !ValidOfficeText(edit.Value) {
			return nil, fmt.Errorf("text target %q needs one single-line text value", edit.Target)
		}
		seen[edit.Target] = true
		field, err := text.field(edit.Target)
		if err != nil {
			return nil, err
		}
		changes = append(changes, TextChange{edit.Target, field.value, edit.Value})
	}
	return changes, nil
}

func (text *NamedText) Write(ctx context.Context, destination string, edits []TextEdit) (err error) {
	changes, err := text.Preview(edits)
	if err != nil {
		return err
	}
	output, err := os.OpenFile(destination, os.O_WRONLY|os.O_CREATE|os.O_EXCL, 0o600)
	if err != nil {
		return err
	}
	defer func() { err = errors.Join(err, output.Close()) }()
	return writeEditedWorkbook(ctx, text.doc, output, text.edits(changes), nil)
}

func (text *NamedText) edits(changes []TextChange) map[string][]xmlEdit {
	parts := make(map[string][]xmlEdit)
	for _, change := range changes {
		field, _ := text.field(change.Target)
		if field.placeholder != nil {
			parts[field.part] = append(parts[field.part], *field.placeholder)
		}
		for i, slot := range field.slots {
			value := ""
			if i == 0 {
				value = change.After
			}
			parts[field.part] = append(parts[field.part], xmlEdit{slot.start, slot.end, slot.render(value)})
		}
	}
	for _, edits := range parts {
		slices.SortFunc(edits, func(a, b xmlEdit) int {
			if a.start < b.start {
				return -1
			}
			if a.start > b.start {
				return 1
			}
			return 0
		})
	}
	return parts
}

func VerifyNamedText(ctx context.Context, destination string, app App, edits []TextEdit) error {
	text, err := OpenNamedText(ctx, destination, app)
	if err != nil {
		return err
	}
	defer text.Close()
	changes, err := text.Preview(edits)
	if err != nil {
		return err
	}
	for _, change := range changes {
		if change.Before != change.After {
			return fmt.Errorf("saved text target %q differs from its intended value", change.Target)
		}
	}
	return nil
}

func (slot textSlot) render(value string) string {
	tag := slot.tag.Copy()
	found := false
	for i := range tag.Attr {
		if tag.Attr[i].Name == (xml.Name{Space: "xml", Local: "space"}) {
			tag.Attr[i].Value = "preserve"
			found = true
		}
	}
	if !found && value != strings.TrimSpace(value) {
		tag.Attr = append(tag.Attr, xml.Attr{Name: xml.Name{Space: "xml", Local: "space"}, Value: "preserve"})
	}
	var out strings.Builder
	out.WriteString(xmlTag(tag, false))
	_ = xml.EscapeText(&out, []byte(value))
	out.WriteString("</" + qualified(tag.Name) + ">")
	return out.String()
}

type officeXMLNode struct {
	element         xml.StartElement
	start, tagEnd   int64
	closeStart, end int64
	children        []*officeXMLNode
	value           string
}

func readOfficeTextXML(part *zip.File) ([]byte, *officeXMLNode, error) {
	if part == nil || part.UncompressedSize64 > staging.RecordBytes {
		return nil, nil, fmt.Errorf("missing or oversized Office text part")
	}
	file, err := part.Open()
	if err != nil {
		return nil, nil, err
	}
	defer file.Close()
	body, err := io.ReadAll(io.LimitReader(file, staging.RecordBytes+1))
	if err != nil {
		return nil, nil, err
	}
	if len(body) > staging.RecordBytes {
		return nil, nil, fmt.Errorf("oversized Office text part %s", part.Name)
	}
	d := xml.NewDecoder(bytes.NewReader(body))
	root := &officeXMLNode{}
	stack := []*officeXMLNode{root}
	for {
		start := d.InputOffset()
		token, err := d.Token()
		if errors.Is(err, io.EOF) {
			break
		}
		if err != nil {
			return nil, nil, err
		}
		current := stack[len(stack)-1]
		switch element := token.(type) {
		case xml.StartElement:
			if len(stack) >= 128 {
				return nil, nil, fmt.Errorf("Office XML exceeds the nesting limit")
			}
			node := &officeXMLNode{element: element.Copy(), start: start, tagEnd: d.InputOffset()}
			current.children = append(current.children, node)
			stack = append(stack, node)
		case xml.EndElement:
			current.closeStart = start
			current.end = d.InputOffset()
			stack = stack[:len(stack)-1]
		case xml.CharData:
			switch current.element.Name.Local {
			case "t", "f", "v":
				if len(current.value) > 4096 {
					continue
				}
				current.value += string(element)
			}
		}
	}
	if len(stack) != 1 || len(root.children) != 1 {
		return nil, nil, fmt.Errorf("invalid Office XML part")
	}
	return body, root.children[0], nil
}

func (node *officeXMLNode) child(namespace, name string) *officeXMLNode {
	if node != nil {
		for _, child := range node.children {
			if child.element.Name == (xml.Name{Space: namespace, Local: name}) {
				return child
			}
		}
	}
	return nil
}

func (text *NamedText) read(ctx context.Context, app App) error {
	if app == WordApp {
		const part = "word/document.xml"
		body, document, err := readOfficeTextXML(text.doc.parts[part])
		if err != nil {
			return err
		}
		if document.element.Name != (xml.Name{Space: wordNS, Local: "document"}) {
			return fmt.Errorf("the file is not a supported Word document")
		}
		text.wordFields(body, document.child(wordNS, "body"), part)
		return ctx.Err()
	}
	slides, err := text.doc.presentationSlides()
	if err != nil {
		return err
	}
	for index, slide := range slides {
		if err := ctx.Err(); err != nil {
			return err
		}
		scoped, _, err := text.doc.slideText(slide.part)
		if err != nil {
			return err
		}
		names := scoped.Fields()
		info := SlideTextFields{ID: slide.id, Number: index + 1, Fields: names}
		if len(names) > 0 {
			field, _ := scoped.field(names[0])
			info.Title = field.value
		}
		text.slides = append(text.slides, info)
		for name, fields := range scoped.fields {
			text.fields[name] = append(text.fields[name], fields...)
		}
	}
	return nil
}

func (doc *document) slideText(part string) (*NamedText, *officeXMLNode, error) {
	body, slide, err := readOfficeTextXML(doc.parts[part])
	if err != nil {
		return nil, nil, err
	}
	tree := slide.child(presentationNS, "cSld").child(presentationNS, "spTree")
	if tree == nil {
		return nil, nil, fmt.Errorf("missing shape tree in %s", part)
	}
	text := &NamedText{doc: doc, fields: make(map[string][]namedField)}
	for _, shape := range tree.children {
		if shape.element.Name != (xml.Name{Space: presentationNS, Local: "sp"}) {
			continue
		}
		properties := shape.child(presentationNS, "nvSpPr").child(presentationNS, "cNvPr")
		if properties != nil {
			name := attribute(properties.element, "", "name")
			text.addField(name, part, body, shape.child(presentationNS, "txBody"), drawingNS, nil)
		}
	}
	return text, slide, nil
}

func (text *NamedText) wordFields(body []byte, node *officeXMLNode, part string) {
	if node == nil {
		return
	}
	if node.element.Name == (xml.Name{Space: wordNS, Local: "sdt"}) {
		props := node.child(wordNS, "sdtPr")
		tag := props.child(wordNS, "tag")
		if tag == nil {
			return
		}
		name := attribute(tag.element, wordNS, "val")
		var content *officeXMLNode
		if props.child(wordNS, "text") != nil && props.child(wordNS, "dataBinding") == nil &&
			props.child(wordNS, "temporary") == nil {
			lockType := ""
			if lock := props.child(wordNS, "lock"); lock != nil {
				lockType = attribute(lock.element, wordNS, "val")
			}
			if lockType != "sdtContentLocked" && lockType != "contentLocked" {
				content = node.child(wordNS, "sdtContent")
			}
		}
		text.addField(name, part, body, content, wordNS, props.child(wordNS, "showingPlcHdr"))
		return
	}
	for _, child := range node.children {
		text.wordFields(body, child, part)
	}
}

func (text *NamedText) addField(name, part string, body []byte, content *officeXMLNode, namespace string, placeholder *officeXMLNode) {
	if strings.TrimSpace(name) == "" || !ValidOfficeText(name) {
		return
	}
	field := namedField{part: part}
	var paragraphs int
	var value strings.Builder
	if content != nil && collectTextSlots(body, content, namespace, &field.slots, &paragraphs, &value) &&
		paragraphs <= 1 && ValidOfficeText(value.String()) {
		field.value = value.String()
		if placeholder != nil {
			field.placeholder = &xmlEdit{start: placeholder.start, end: placeholder.end}
			field.value = ""
		}
	} else {
		field.slots = nil
	}
	text.fields[name] = append(text.fields[name], field)
}

func collectTextSlots(body []byte, node *officeXMLNode, namespace string, slots *[]textSlot, paragraphs *int, value *strings.Builder) bool {
	if node.element.Name.Space == namespace {
		switch node.element.Name.Local {
		case "p":
			*paragraphs += 1
		case "pPr", "rPr", "bodyPr", "lstStyle", "endParaRPr":
			return true
		case "sdt", "fld", "fldChar", "instrText", "br", "tab", "cr", "drawing", "object", "ins", "del", "hyperlink":
			return false
		case "t":
			if len(node.children) != 0 || !ValidOfficeText(node.value) {
				return false
			}
			raw, err := xml.NewDecoder(bytes.NewReader(body[node.start:node.tagEnd])).RawToken()
			tag, ok := raw.(xml.StartElement)
			if err != nil || !ok {
				return false
			}
			*slots = append(*slots, textSlot{node.start, node.end, tag})
			value.WriteString(node.value)
			return true
		}
	}
	for _, child := range node.children {
		if !collectTextSlots(body, child, namespace, slots, paragraphs, value) {
			return false
		}
	}
	return true
}
