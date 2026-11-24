package ooxml

import (
	"encoding/xml"
	"fmt"
	"slices"
	"strings"
)

const wordNS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

type Word struct {
	Body  WordContent
	parts []wordPart
}

type WordContent struct {
	Paragraphs []Paragraph `xml:"http://schemas.openxmlformats.org/wordprocessingml/2006/main p"`
	Tables     []Table     `xml:"http://schemas.openxmlformats.org/wordprocessingml/2006/main tbl"`
}

type wordPart struct {
	name    string
	content WordContent
}

type Paragraph struct {
	Text  string
	Style string
	marks []bookmark
}

type bookmark struct {
	name       string
	start, end int
	closed     bool
}

type Table struct {
	Properties struct {
		Caption wordValue `xml:"http://schemas.openxmlformats.org/wordprocessingml/2006/main tblCaption"`
		Style   wordValue `xml:"http://schemas.openxmlformats.org/wordprocessingml/2006/main tblStyle"`
	} `xml:"http://schemas.openxmlformats.org/wordprocessingml/2006/main tblPr"`
	Rows []Row `xml:"http://schemas.openxmlformats.org/wordprocessingml/2006/main tr"`
}

type wordValue struct {
	Value string `xml:"http://schemas.openxmlformats.org/wordprocessingml/2006/main val,attr"`
}

type Row struct {
	Cells []Cell `xml:"http://schemas.openxmlformats.org/wordprocessingml/2006/main tc"`
}

type Cell struct {
	Paragraphs []Paragraph `xml:"http://schemas.openxmlformats.org/wordprocessingml/2006/main p"`
}

func ReadWord(path string) (Word, error) {
	var result Word
	doc, err := open(path)
	if err != nil {
		return result, err
	}
	defer doc.file.Close()
	var data struct {
		XMLName xml.Name    `xml:"http://schemas.openxmlformats.org/wordprocessingml/2006/main document"`
		Body    WordContent `xml:"http://schemas.openxmlformats.org/wordprocessingml/2006/main body"`
	}
	if err := doc.decode("word/document.xml", &data); err != nil {
		return result, err
	}
	result.Body = data.Body
	names := make([]string, 0)
	for name := range doc.parts {
		if strings.HasSuffix(name, ".xml") &&
			(strings.HasPrefix(name, "word/header") || strings.HasPrefix(name, "word/footer")) {
			names = append(names, name)
		}
	}
	slices.Sort(names)
	for _, name := range names {
		part := wordPart{name: name}
		if err := doc.decode(name, &part.content); err != nil {
			return result, err
		}
		result.parts = append(result.parts, part)
	}
	return result, nil
}

func (paragraph *Paragraph) UnmarshalXML(decoder *xml.Decoder, start xml.StartElement) error {
	var text strings.Builder
	depth := 1
	var active map[string]int
	for depth > 0 {
		token, err := decoder.Token()
		if err != nil {
			return err
		}
		switch node := token.(type) {
		case xml.StartElement:
			if node.Name.Space == wordNS {
				switch node.Name.Local {
				case "t":
					var value string
					if err := decoder.DecodeElement(&value, &node); err != nil {
						return err
					}
					text.WriteString(value)
					continue
				case "tab":
					text.WriteByte('\t')
				case "br", "cr":
					text.WriteByte('\n')
				case "pStyle":
					paragraph.Style = attribute(node, wordNS, "val")
				case "bookmarkStart":
					id := attribute(node, wordNS, "id")
					if active == nil {
						active = make(map[string]int)
					}
					active[id] = len(paragraph.marks)
					paragraph.marks = append(paragraph.marks, bookmark{
						name: attribute(node, wordNS, "name"), start: text.Len(),
					})
				case "bookmarkEnd":
					id := attribute(node, wordNS, "id")
					if index, found := active[id]; found {
						paragraph.marks[index].end = text.Len()
						paragraph.marks[index].closed = true
						delete(active, id)
					}
				}
			}
			depth++
		case xml.EndElement:
			depth--
		}
	}
	paragraph.Text = text.String()
	return nil
}

func (content *WordContent) Table(caption string) (int, *Table, error) {
	found := -1
	for i, table := range content.Tables {
		if table.Properties.Caption.Value == caption {
			if found >= 0 {
				return 0, nil, fmt.Errorf("Word table caption %q is ambiguous", caption)
			}
			found = i
		}
	}
	if found < 0 {
		return 0, nil, fmt.Errorf("Word table caption %q is missing", caption)
	}
	return found + 1, &content.Tables[found], nil
}

func (content *WordContent) Bookmark(name string) (*Paragraph, int, int, error) {
	var found *Paragraph
	var start, end int
	for _, paragraph := range content.paragraphs() {
		for _, mark := range paragraph.marks {
			if mark.name != name {
				continue
			}
			if found != nil || !mark.closed {
				return nil, 0, 0, fmt.Errorf("Word bookmark %q must be a unique span within one paragraph", name)
			}
			found, start, end = paragraph, mark.start, mark.end
		}
	}
	if found == nil {
		return nil, 0, 0, fmt.Errorf("Word bookmark %q is missing", name)
	}
	return found, start, end, nil
}

func (content *WordContent) paragraphs() []*Paragraph {
	paragraphs := make([]*Paragraph, 0, len(content.Paragraphs))
	for i := range content.Paragraphs {
		paragraphs = append(paragraphs, &content.Paragraphs[i])
	}
	for _, table := range content.Tables {
		for _, row := range table.Rows {
			for _, cell := range row.Cells {
				for i := range cell.Paragraphs {
					paragraphs = append(paragraphs, &cell.Paragraphs[i])
				}
			}
		}
	}
	return paragraphs
}

func (word *Word) Texts() []string {
	var texts []string
	for _, paragraph := range word.Body.paragraphs() {
		texts = append(texts, paragraph.Text)
	}
	for _, part := range word.parts {
		for _, paragraph := range part.content.paragraphs() {
			texts = append(texts, paragraph.Text)
		}
	}
	return texts
}

// CheckWord verifies the saved paragraph styles, table structure, and text.
// replacements apply to the original sections when the job fills a template.
// rows contains extra text rows appended to the one designated body table.
func CheckWord(expected, actual Word, replacements *strings.Replacer, table int, rows [][]string) error {
	if err := checkContent(expected.Body, actual.Body, replacements, table, rows); err != nil {
		return err
	}
	if len(expected.parts) != len(actual.parts) {
		return fmt.Errorf("saved Word header or footer parts changed")
	}
	for i, part := range expected.parts {
		if part.name != actual.parts[i].name {
			return fmt.Errorf("saved Word header or footer identity changed")
		}
		if err := checkContent(part.content, actual.parts[i].content, replacements, 0, nil); err != nil {
			return fmt.Errorf("%s: %w", part.name, err)
		}
	}
	return nil
}

func checkContent(expected, actual WordContent, replacements *strings.Replacer, appendedTable int, appended [][]string) error {
	if err := checkParagraphs(expected.Paragraphs, actual.Paragraphs, replacements); err != nil {
		return err
	}
	if len(expected.Tables) != len(actual.Tables) {
		return fmt.Errorf("saved Word table count changed")
	}
	for i, want := range expected.Tables {
		got := actual.Tables[i]
		var additional [][]string
		if i+1 == appendedTable {
			additional = appended
		}
		if got.Properties != want.Properties || len(got.Rows) != len(want.Rows)+len(additional) {
			return fmt.Errorf("saved Word table %d differs in caption, style, or row count", i+1)
		}
		for j, row := range want.Rows {
			gotRow := got.Rows[j]
			if len(gotRow.Cells) != len(row.Cells) {
				return fmt.Errorf("saved Word table %d row %d has an unexpected cell count", i+1, j+1)
			}
			for k, cell := range row.Cells {
				if err := checkParagraphs(cell.Paragraphs, gotRow.Cells[k].Paragraphs, replacements); err != nil {
					return fmt.Errorf("saved Word table %d row %d cell %d: %w", i+1, j+1, k+1, err)
				}
			}
		}
		for offset, wantRow := range additional {
			j := len(want.Rows) + offset
			gotRow := got.Rows[j]
			if len(gotRow.Cells) != len(wantRow) {
				return fmt.Errorf("saved Word line item %d has an unexpected cell count", offset+1)
			}
			for k, value := range wantRow {
				if gotRow.Cells[k].Text() != value {
					return fmt.Errorf("saved Word line item %d cell %d differs from the prepared value", offset+1, k+1)
				}
			}
		}
	}
	return nil
}

func checkParagraphs(expected, actual []Paragraph, replacements *strings.Replacer) error {
	if len(expected) != len(actual) {
		return fmt.Errorf("saved Word paragraph count changed")
	}
	for i, want := range expected {
		text := want.Text
		if replacements != nil {
			text = replacements.Replace(text)
		}
		if actual[i].Text != text || actual[i].Style != want.Style {
			return fmt.Errorf("saved Word paragraph %d differs in text or style", i+1)
		}
	}
	return nil
}

func (cell Cell) Text() string {
	var values []string
	for _, paragraph := range cell.Paragraphs {
		values = append(values, paragraph.Text)
	}
	return strings.Join(values, "\n")
}
