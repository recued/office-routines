package ooxml

import (
	"archive/zip"
	"context"
	"encoding/xml"
	"errors"
	"fmt"
	"io"
	"os"
	"slices"
	"strconv"
	"strings"
)

// The formula identifies only formatting that belongs to Compare amounts.
// Excel may add a leading equals sign when it exposes a saved rule.
const reviewFormula = `N("OfficeRoutines amount review v1")=0`
const legacyReviewFormula = `N("OfficeRelay amount review v1")=0`
const reviewFill = `<fill><patternFill><bgColor rgb="FFFFD789"/></patternFill></fill>`

type differentialStyles struct {
	Styles *struct {
		Body  string `xml:",innerxml"`
		Items []struct {
			Body string `xml:",innerxml"`
		} `xml:"dxf"`
	} `xml:"dxfs"`
}

func (book *Workbook) reviewStyle() (string, int, []xmlEdit, error) {
	var part string
	for _, link := range book.links {
		if strings.HasSuffix(link.kind, "/styles") {
			part = link.part
			break
		}
	}
	if part == "" {
		return "", 0, nil, fmt.Errorf("the workbook needs a saved Excel styles part to add review marks")
	}
	var info differentialStyles
	if err := book.doc.decode(part, &info); err != nil {
		return "", 0, nil, err
	}
	id := 0
	if info.Styles != nil {
		for i, style := range info.Styles.Items {
			if style.Body == reviewFill {
				return part, i, nil, nil
			}
		}
		id = len(info.Styles.Items)
	}
	var prefix string
	added := false
	edits, err := editMetadata(book.doc.parts[part], func(token xml.Token, depth int) metadataEdit {
		if start, ok := token.(xml.StartElement); ok {
			if depth == 0 {
				prefix = start.Name.Space
			}
			if depth == 1 && !added && start.Name.Local == "dxfs" {
				added = true
				setXMLAttribute(&start, "count", strconv.Itoa(id+1))
				return metadataEdit{remove: true, before: xmlTag(start, false) + info.Styles.Body +
					reviewStyleXML() + "</" + qualified(start.Name) + ">"}
			}
		}
		if !added && info.Styles == nil && reviewStylesBoundary(token, depth) {
			added = true
			tag := xml.StartElement{Name: xml.Name{Space: prefix, Local: "dxfs"}}
			setXMLAttribute(&tag, "count", "1")
			return metadataEdit{before: xmlTag(tag, false) + reviewStyleXML() + "</" + qualified(tag.Name) + ">"}
		}
		return metadataEdit{}
	})
	return part, id, edits, err
}

func reviewStyleXML() string {
	return `<dxf xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` + reviewFill + "</dxf>"
}

func reviewStylesBoundary(token xml.Token, depth int) bool {
	switch element := token.(type) {
	case xml.StartElement:
		return depth == 1 && slices.Contains([]string{"tableStyles", "colors", "extLst"}, element.Name.Local)
	case xml.EndElement:
		return depth == 0
	}
	return false
}

var afterReviewFormatting = []string{
	"dataValidations", "hyperlinks", "printOptions", "pageMargins", "pageSetup", "headerFooter",
	"rowBreaks", "colBreaks", "customProperties", "cellWatches", "ignoredErrors", "smartTags",
	"drawing", "legacyDrawing", "legacyDrawingHF", "drawingHF", "picture", "oleObjects", "controls",
	"webPublishItems", "tableParts", "extLst",
}

type reviewFormatBlock struct {
	ranges     string
	rules      int
	marks      []xmlEdit
	priorities []reviewPriority
}

type reviewPriority struct {
	start, end int64
	tag        xml.StartElement
	value      int
	closed     bool
}

// Scan only conditional-formatting metadata. Change byte ranges instead of
// resaving worksheet XML, so cells, user rules, and unsupported parts retain
// their original representation.
func scanReviewMarks(ctx context.Context, part *zip.File, newRanges []string, style int) ([]xmlEdit, []string, error) {
	file, err := part.Open()
	if err != nil {
		return nil, nil, err
	}
	defer file.Close()
	records := newXMLRecords(file)
	d := records.decoder
	var edits []xmlEdit
	var found []string
	depth := 0
	var priorities []reviewPriority
	insertAt := int64(-1)
	for {
		if err := ctx.Err(); err != nil {
			return nil, nil, err
		}
		records.input.Reset()
		at := d.InputOffset()
		token, err := d.RawToken()
		if errors.Is(err, io.EOF) {
			break
		}
		if err != nil {
			return nil, nil, err
		}
		switch element := token.(type) {
		case xml.StartElement:
			if depth == 1 && element.Name.Local == "conditionalFormatting" {
				block, err := readReviewBlock(records, element, len(newRanges) > 0)
				if err != nil {
					return nil, nil, err
				}
				if len(block.marks) > 0 {
					for range block.marks {
						found = append(found, strings.Fields(block.ranges)...)
					}
					if block.rules == len(block.marks) {
						edits = append(edits, xmlEdit{start: at, end: d.InputOffset()})
					} else {
						edits = append(edits, block.marks...)
					}
				}
				priorities = append(priorities, block.priorities...)
				continue
			}
			if depth == 1 && insertAt == -1 && slices.Contains(afterReviewFormatting, element.Name.Local) {
				insertAt = at
			}
			depth++
		case xml.EndElement:
			depth--
			if depth == 0 && insertAt == -1 {
				insertAt = at
			}
		}
	}
	if len(newRanges) > 0 {
		if insertAt < 0 {
			return nil, nil, fmt.Errorf("cannot add review formatting to %s", part.Name)
		}
		const rangesPerRule = 400
		ruleCount := (len(newRanges) + rangesPerRule - 1) / rangesPerRule
		// Give review fills precedence while preserving the order of every
		// existing rule. Once moved out of the way, existing rules keep their
		// priorities on subsequent review runs.
		if slices.ContainsFunc(priorities, func(rule reviewPriority) bool { return rule.value <= ruleCount }) {
			for _, rule := range priorities {
				if rule.value > 2147483647-ruleCount {
					return nil, nil, fmt.Errorf("invalid conditional-format priority in %s", part.Name)
				}
				setXMLAttribute(&rule.tag, "priority", strconv.Itoa(rule.value+ruleCount))
				edits = append(edits, xmlEdit{rule.start, rule.end, xmlTag(rule.tag, rule.closed)})
			}
		}
		var markup strings.Builder
		priority := 0
		for group := range slices.Chunk(newRanges, rangesPerRule) {
			priority++
			fmt.Fprint(&markup, `<conditionalFormatting xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" sqref="`)
			_ = xml.EscapeText(&markup, []byte(strings.Join(group, " ")))
			fmt.Fprintf(&markup, `"><cfRule type="expression" dxfId="%d" priority="%d" stopIfTrue="0"><formula>`, style, priority)
			_ = xml.EscapeText(&markup, []byte(reviewFormula))
			markup.WriteString("</formula></cfRule></conditionalFormatting>")
		}
		edits = append(edits, xmlEdit{start: insertAt, end: insertAt, replacement: markup.String()})
	}
	slices.SortStableFunc(edits, func(a, b xmlEdit) int {
		if a.start < b.start {
			return -1
		}
		if a.start > b.start {
			return 1
		}
		return 0
	})
	return edits, found, nil
}

func readReviewBlock(records xmlRecords, root xml.StartElement, capturePriorities bool) (reviewFormatBlock, error) {
	var result reviewFormatBlock
	for _, attribute := range root.Attr {
		if attribute.Name.Local == "sqref" {
			result.ranges = attribute.Value
		}
	}
	d := records.decoder
	for {
		records.input.Reset()
		start := d.InputOffset()
		token, err := d.RawToken()
		if err != nil {
			return result, err
		}
		switch rule := token.(type) {
		case xml.EndElement:
			return result, nil
		case xml.StartElement:
			if rule.Name.Local != "cfRule" {
				if err := skipRawElement(d, records.input); err != nil {
					return result, err
				}
				continue
			}
			result.rules++
			tagEnd := d.InputOffset()
			priority := 0
			expression := false
			for _, attribute := range rule.Attr {
				switch attribute.Name.Local {
				case "priority":
					priority, _ = strconv.Atoi(attribute.Value)
				case "type":
					expression = attribute.Value == "expression"
				}
			}
			var formula strings.Builder
			depth := 1
			formulaDepth := 0
			for depth > 0 {
				records.input.Reset()
				nested, err := d.RawToken()
				if err != nil {
					return result, err
				}
				switch element := nested.(type) {
				case xml.StartElement:
					depth++
					if depth == 2 && element.Name.Local == "formula" {
						formulaDepth = depth
					}
				case xml.EndElement:
					if depth == formulaDepth {
						formulaDepth = 0
					}
					depth--
				case xml.CharData:
					if formulaDepth != 0 && formula.Len() <= len(reviewFormula)+32 {
						formula.Write(element)
					}
				}
			}
			marker := strings.TrimPrefix(strings.TrimSpace(formula.String()), "=")
			if expression && (marker == reviewFormula || marker == legacyReviewFormula) {
				result.marks = append(result.marks, xmlEdit{start: start, end: d.InputOffset()})
			} else if capturePriorities && priority > 0 {
				result.priorities = append(result.priorities, reviewPriority{
					start: start, end: tagEnd, tag: rule.Copy(), value: priority, closed: tagEnd == d.InputOffset(),
				})
			}
		}
	}
}

// WriteReviewCopy removes prior review rules and applies the requested ranges
// to a staged copy. The workbook must be reopened to check the saved marks.
func (book *Workbook) WriteReviewCopy(ctx context.Context, destination string, ranges map[string][]string) (err error) {
	parts := make(map[string][]xmlEdit)
	style := 0
	for _, sheetRanges := range ranges {
		if len(sheetRanges) > 0 {
			part, id, edits, err := book.reviewStyle()
			if err != nil {
				return err
			}
			style, parts[part] = id, edits
			break
		}
	}
	for _, sheet := range book.sheets {
		edits, _, err := scanReviewMarks(ctx, book.doc.parts[sheet.part], ranges[sheet.name], style)
		if err != nil {
			return err
		}
		parts[sheet.part] = edits
	}
	output, err := os.OpenFile(destination, os.O_WRONLY|os.O_CREATE|os.O_EXCL, 0o600)
	if err != nil {
		return err
	}
	defer func() { err = errors.Join(err, output.Close()) }()
	return writeEditedWorkbook(ctx, book.doc, output, parts, nil)
}

func (book *Workbook) VerifyReviewMarks(ctx context.Context, ranges map[string][]string) error {
	for _, sheet := range book.sheets {
		_, actual, err := scanReviewMarks(ctx, book.doc.parts[sheet.part], nil, 0)
		if err != nil {
			return err
		}
		slices.Sort(actual)
		expected := slices.Clone(ranges[sheet.name])
		slices.Sort(expected)
		if !slices.Equal(actual, expected) {
			return fmt.Errorf("review marks in %q did not survive saving", sheet.name)
		}
	}
	return nil
}
