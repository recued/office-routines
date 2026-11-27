package ooxml

import (
	"archive/zip"
	"bytes"
	"context"
	"encoding/xml"
	"errors"
	"fmt"
	"os"
	"path"
	"slices"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"
	"officeroutines/internal/staging"
)

const chartNS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
const chartRelationshipsNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

// UpdateChartSeries validates the selected backing cells and stages both the
// chart's cache and its embedded workbook. An empty destination previews it.
func UpdateChartSeries(ctx context.Context, source, destination string, chart Chart, index int) (err error) {
	doc, err := open(source)
	if err != nil {
		return err
	}
	defer doc.file.Close()
	doc.decodeLimit = staging.RecordBytes
	body, root, err := readOfficeTextXML(doc.parts[chart.part])
	if err != nil {
		return err
	}
	plot := root.child(chartNS, "chart").child(chartNS, "plotArea")
	if plot == nil {
		return fmt.Errorf("the selected chart has no supported plot")
	}
	var series []*officeXMLNode
	for _, component := range plot.children {
		for _, element := range component.children {
			if element.element.Name == (xml.Name{Space: chartNS, Local: "ser"}) {
				series = append(series, element)
			}
		}
	}
	if index <= 0 || index > len(series) || len(series) != len(chart.Series) {
		return fmt.Errorf("the chart series changed during preparation")
	}
	selected := series[index-1]
	values := chart.Series[index-1].Values
	container := selected.child(chartNS, "val")
	cache := container.child(chartNS, "numLit")
	ref := container.child(chartNS, "numRef")
	var workbookPart string
	var workbookData []byte
	var cells chartRange
	if ref != nil {
		cache = ref.child(chartNS, "numCache")
		workbookPart, cells, workbookData, err = prepareChartWorkbook(doc, chart.part, root, selected, ref, chart.Series[index-1], destination != "")
		if err != nil {
			return err
		}
	}
	if cache == nil {
		return fmt.Errorf("the chart series needs numeric values")
	}
	seen := make([]bool, len(values))
	var edits []xmlEdit
	for _, point := range cache.children {
		if point.element.Name != (xml.Name{Space: chartNS, Local: "pt"}) {
			continue
		}
		i, err := strconv.Atoi(attribute(point.element, "", "idx"))
		value := point.child(chartNS, "v")
		if err != nil || i < 0 || i >= len(values) || seen[i] || value == nil {
			return fmt.Errorf("the chart values have missing or ambiguous positions")
		}
		token, err := xml.NewDecoder(bytes.NewReader(body[value.start:value.tagEnd])).RawToken()
		if err != nil {
			return err
		}
		tag, ok := token.(xml.StartElement)
		if !ok {
			return fmt.Errorf("an embedded chart value has invalid XML")
		}
		slot := textSlot{start: value.start, end: value.end, tag: tag}
		edits = append(edits, xmlEdit{slot.start, slot.end, slot.render(values[i])})
		seen[i] = true
	}
	if slices.Contains(seen, false) {
		return fmt.Errorf("the chart values are missing one or more categories")
	}
	if destination == "" {
		return ctx.Err()
	}
	parts := map[string][]xmlEdit{chart.part: edits}
	if workbookPart != "" {
		parts[workbookPart] = []xmlEdit{{start: 0, end: int64(doc.parts[workbookPart].UncompressedSize64), replacement: string(workbookData)}}
	}
	file, err := os.OpenFile(destination, os.O_WRONLY|os.O_CREATE|os.O_EXCL, 0o600)
	if err != nil {
		return err
	}
	err = errors.Join(writeEditedWorkbook(ctx, doc, file, parts, nil), file.Close())
	if err != nil || workbookPart == "" {
		return err
	}
	checked, err := open(destination)
	if err != nil {
		return err
	}
	defer checked.file.Close()
	book, err := openChartWorkbook(checked.parts[workbookPart])
	if err != nil {
		return err
	}
	defer book.Close()
	for i, cell := range cells.names() {
		value, err := chartCell(book, cells.sheet, cell)
		if err != nil || value != values[i] {
			return fmt.Errorf("embedded chart cell %s did not verify", cell)
		}
	}
	return nil
}

func openChartWorkbook(member *zip.File) (*excelize.File, error) {
	if member == nil || member.UncompressedSize64 > staging.RecordBytes {
		return nil, fmt.Errorf("the chart needs a small embedded XLSX data file")
	}
	reader, err := member.Open()
	if err != nil {
		return nil, err
	}
	defer reader.Close()
	return excelize.OpenReader(reader, excelize.Options{UnzipSizeLimit: 32 << 20, UnzipXMLSizeLimit: staging.RecordBytes})
}

func prepareChartWorkbook(doc *document, chartPart string, root, series, ref *officeXMLNode, intended Series, write bool) (string, chartRange, []byte, error) {
	var cells chartRange
	formula := ref.child(chartNS, "f")
	data := root.child(chartNS, "externalData")
	if formula == nil || data == nil {
		return "", cells, nil, fmt.Errorf("the chart needs an embedded workbook range")
	}
	refs, err := doc.relationships(chartPart)
	if err != nil {
		return "", cells, nil, err
	}
	link := refs[attribute(data.element, chartRelationshipsNS, "id")]
	if !strings.HasSuffix(link.kind, "/package") || !strings.EqualFold(path.Ext(link.part), ".xlsx") {
		return "", cells, nil, fmt.Errorf("the chart data must be an embedded XLSX workbook")
	}
	if err := checkChartWorkbookSharing(doc, chartPart, link.part); err != nil {
		return "", cells, nil, err
	}
	cells, err = parseChartRange(formula.value)
	if err != nil || !cells.vector(len(intended.Values)) {
		return "", cells, nil, fmt.Errorf("the series needs one rectangular row or column for its data")
	}
	if err := checkChartReferences(root, formula, cells); err != nil {
		return "", cells, nil, err
	}
	book, err := openChartWorkbook(doc.parts[link.part])
	if err != nil {
		return "", cells, nil, err
	}
	defer book.Close()
	categories := series.child(chartNS, "cat")
	categoryRef := categories.child(chartNS, "strRef")
	if categoryRef == nil {
		categoryRef = categories.child(chartNS, "numRef")
	}
	if categoryRef != nil {
		categoryFormula := categoryRef.child(chartNS, "f")
		if categoryFormula == nil {
			return "", cells, nil, fmt.Errorf("missing embedded chart category range")
		}
		keys, err := parseChartRange(categoryFormula.value)
		if err != nil || !keys.vector(len(intended.Categories)) {
			return "", cells, nil, fmt.Errorf("the embedded chart categories need one row or column")
		}
		for i, cell := range keys.names() {
			actual, err := book.GetCellValue(keys.sheet, cell, excelize.Options{RawCellValue: true})
			if err != nil || actual != intended.Categories[i] {
				return "", cells, nil, fmt.Errorf("embedded chart categories differ from the displayed categories")
			}
		}
	}
	for i, cell := range cells.names() {
		if _, err := chartCell(book, cells.sheet, cell); err != nil {
			return "", cells, nil, err
		}
		if write {
			value, err := strconv.ParseInt(intended.Values[i], 10, 64)
			if err != nil {
				return "", cells, nil, err
			}
			if err := book.SetCellInt(cells.sheet, cell, value); err != nil {
				return "", cells, nil, err
			}
		}
	}
	if !write {
		return link.part, cells, nil, nil
	}
	buffer, err := book.WriteToBuffer()
	if err != nil {
		return "", cells, nil, err
	}
	return link.part, cells, buffer.Bytes(), nil
}

func chartCell(book *excelize.File, sheet, cell string) (string, error) {
	formula, err := book.GetCellFormula(sheet, cell)
	if err != nil || formula != "" {
		return "", fmt.Errorf("embedded chart value %s must be a numeric literal", cell)
	}
	kind, err := book.GetCellType(sheet, cell)
	if err != nil || kind != excelize.CellTypeNumber && kind != excelize.CellTypeUnset {
		return "", fmt.Errorf("embedded chart value %s must be a numeric literal", cell)
	}
	value, err := book.GetCellValue(sheet, cell, excelize.Options{RawCellValue: true})
	_, parseErr := strconv.ParseFloat(value, 64)
	if err != nil || parseErr != nil {
		return "", fmt.Errorf("embedded chart value %s must be a numeric literal", cell)
	}
	return value, nil
}

type chartRange struct {
	sheet       string
	left, right int
	top, bottom int
}

func parseChartRange(reference string) (chartRange, error) {
	var result chartRange
	split := strings.LastIndexByte(reference, '!')
	if split < 1 || strings.ContainsAny(reference[:split], "[]") {
		return result, fmt.Errorf("unsupported chart range %q", reference)
	}
	first, last, ranged := strings.Cut(reference[split+1:], ":")
	if !ranged {
		last = first
	}
	sheet := reference[:split]
	if len(sheet) >= 2 && strings.HasPrefix(sheet, "'") && strings.HasSuffix(sheet, "'") {
		sheet = strings.ReplaceAll(sheet[1:len(sheet)-1], "''", "'")
	}
	left, top, err := excelize.CellNameToCoordinates(first)
	if err != nil {
		return result, err
	}
	right, bottom, err := excelize.CellNameToCoordinates(last)
	if err != nil || right < left || bottom < top {
		return result, fmt.Errorf("unsupported chart range %q", reference)
	}
	return chartRange{sheet: sheet, left: left, right: right, top: top, bottom: bottom}, nil
}

func (area chartRange) vector(count int) bool {
	return area.left == area.right && area.bottom-area.top+1 == count ||
		area.top == area.bottom && area.right-area.left+1 == count
}

func (area chartRange) names() []string {
	cells := make([]string, 0, max(area.right-area.left, area.bottom-area.top)+1)
	for row := area.top; row <= area.bottom; row++ {
		for column := area.left; column <= area.right; column++ {
			cell, _ := excelize.CoordinatesToCellName(column, row)
			cells = append(cells, cell)
		}
	}
	return cells
}

func checkChartReferences(node, selected *officeXMLNode, cells chartRange) error {
	if node == selected {
		return nil
	}
	if node.element.Name == (xml.Name{Space: chartNS, Local: "f"}) {
		other, err := parseChartRange(node.value)
		if err != nil || strings.EqualFold(cells.sheet, other.sheet) &&
			cells.left <= other.right && cells.right >= other.left && cells.top <= other.bottom && cells.bottom >= other.top {
			return fmt.Errorf("the series data range must be independent of other chart fields")
		}
	}
	for _, child := range node.children {
		if err := checkChartReferences(child, selected, cells); err != nil {
			return err
		}
	}
	return nil
}

func checkChartWorkbookSharing(doc *document, chartPart, workbookPart string) error {
	for name := range doc.parts {
		if !strings.HasPrefix(name, "ppt/charts/_rels/") || !strings.HasSuffix(name, ".xml.rels") {
			continue
		}
		part := path.Join("ppt/charts", strings.TrimSuffix(path.Base(name), ".rels"))
		if part == chartPart {
			continue
		}
		refs, err := doc.relationships(part)
		if err != nil {
			return err
		}
		for _, ref := range refs {
			if ref.part == workbookPart {
				return fmt.Errorf("the embedded workbook is shared with another chart")
			}
		}
	}
	return nil
}
