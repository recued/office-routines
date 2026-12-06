package ooxml

import (
	"context"
	"encoding/xml"
	"errors"
	"fmt"
	"io"
	"slices"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"
)

func tableRange(bounds ExcelTableBounds, totals int) string {
	first, _ := excelize.CoordinatesToCellName(bounds.FirstColumn, bounds.FirstRow)
	last, _ := excelize.CoordinatesToCellName(bounds.LastColumn, bounds.LastRow+totals)
	return first + ":" + last
}

func overlaps(a, b ExcelTableBounds) bool {
	return a.FirstRow <= a.LastRow && b.FirstRow <= b.LastRow &&
		a.FirstRow <= b.LastRow && b.FirstRow <= a.LastRow &&
		a.FirstColumn <= b.LastColumn && b.FirstColumn <= a.LastColumn
}

func (fill *TableFill) worksheetEdits(ctx context.Context, sheet worksheet) ([]xmlEdit, error) {
	reader, err := fill.book.doc.parts[sheet.part].Open()
	if err != nil {
		return nil, err
	}
	defer reader.Close()
	records := newXMLRecords(reader)
	var edits []xmlEdit
	for {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		start := records.decoder.InputOffset()
		records.input.Reset()
		token, err := records.decoder.RawToken()
		if errors.Is(err, io.EOF) {
			return edits, nil
		}
		if err != nil {
			return nil, err
		}
		element, ok := token.(xml.StartElement)
		if !ok {
			continue
		}
		switch element.Name.Local {
		case "sheetData":
			rows, err := fill.editSheetData(ctx, records, element.Name.Space)
			if err != nil {
				return nil, err
			}
			edits = append(edits, rows...)
		case "dimension":
			dimension, err := (ExcelTable{Range: attribute(element, "", "ref")}).Bounds()
			if err != nil {
				return nil, err
			}
			bounds := ExcelTableBounds{
				FirstRow: min(dimension.FirstRow, fill.Bounds.FirstRow), LastRow: max(dimension.LastRow, fill.lastRow()),
				FirstColumn: min(dimension.FirstColumn, fill.Bounds.FirstColumn), LastColumn: max(dimension.LastColumn, fill.Bounds.LastColumn),
			}
			if bounds != dimension {
				setXMLAttribute(&element, "ref", tableRange(bounds, 0))
				if err := skipRawElement(records.decoder, records.input); err != nil {
					return nil, err
				}
				edits = append(edits, xmlEdit{start, records.decoder.InputOffset(), xmlTag(element, true)})
			}
		case "mergeCell", "hyperlink":
			if err := fill.checkReference(element.Name.Local, attribute(element, "", "ref")); err != nil {
				return nil, err
			}
		}
	}
}

func (fill *TableFill) checkReference(kind, ref string) error {
	region, err := (ExcelTable{Range: ref}).Bounds()
	if err != nil {
		return fmt.Errorf("invalid %s range %q: %w", kind, ref, err)
	}
	if overlaps(fill.bodyRegion(), region) {
		return fmt.Errorf("the filled table intersects a %s at %s", kind, ref)
	}
	return nil
}

func (fill *TableFill) editSheetData(ctx context.Context, records xmlRecords, prefix string) ([]xmlEdit, error) {
	var edits []xmlEdit
	next := fill.Bounds.FirstRow + 1
	last := 0
	for {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		start := records.decoder.InputOffset()
		records.input.Reset()
		token, err := records.decoder.RawToken()
		if err != nil {
			return nil, err
		}
		switch element := token.(type) {
		case xml.EndElement:
			if element.Name.Local == "sheetData" {
				if rows := fill.newRows(prefix, next, fill.lastRow()); rows != "" {
					edits = append(edits, xmlEdit{start, start, rows})
				}
				return edits, nil
			}
		case xml.StartElement:
			if element.Name.Local != "row" {
				if err := skipRawElement(records.decoder, records.input); err != nil {
					return nil, err
				}
				continue
			}
			number := last + 1
			if value := attribute(element, "", "r"); value != "" {
				var err error
				number, err = strconv.Atoi(value)
				if err != nil || number <= last {
					return nil, fmt.Errorf("invalid worksheet row %q", value)
				}
			}
			last = number
			if rows := fill.newRows(prefix, next, number-1); rows != "" {
				edits = append(edits, xmlEdit{start, start, rows})
			}
			next = max(next, number+1)
			if number <= fill.Bounds.FirstRow || number > fill.bodyRegion().LastRow {
				if err := skipRawElement(records.decoder, records.input); err != nil {
					return nil, err
				}
				continue
			}
			rowEdits, err := fill.editExistingRow(records, element, start, number, fill.cellsXML(prefix, number))
			if err != nil {
				return nil, err
			}
			edits = append(edits, rowEdits...)
		}
	}
}

func (fill *TableFill) editExistingRow(records xmlRecords, row xml.StartElement, start int64, number int, cells string) ([]xmlEdit, error) {
	startEnd := records.decoder.InputOffset()
	column := 0
	var replaceStart, replaceEnd int64 = -1, -1
	var insertAt int64 = -1
	var explicitCells []xmlEdit
	for {
		offset := records.decoder.InputOffset()
		records.input.Reset()
		token, err := records.decoder.RawToken()
		if err != nil {
			return nil, err
		}
		switch element := token.(type) {
		case xml.EndElement:
			if replaceStart < 0 && cells == "" {
				return nil, nil
			}
			// An omitted row number depends on its predecessor. Keep it
			// explicit if rows are inserted immediately before it.
			setXMLAttribute(&row, "r", strconv.Itoa(number))
			row.Attr = slices.DeleteFunc(row.Attr, func(attr xml.Attr) bool { return attr.Name == (xml.Name{Local: "spans"}) })
			header := xmlTag(row, false)
			if startEnd == records.decoder.InputOffset() {
				return []xmlEdit{{start, startEnd, header + cells + "</" + qualified(row.Name) + ">"}}, nil
			}
			if replaceStart < 0 {
				if insertAt < 0 {
					insertAt = offset
				}
				replaceStart, replaceEnd = insertAt, insertAt
			}
			edits := []xmlEdit{{start, startEnd, header}, {replaceStart, replaceEnd, cells}}
			return append(edits, explicitCells...), nil
		case xml.StartElement:
			headerEnd := records.decoder.InputOffset()
			implicit := false
			if element.Name.Local == "c" {
				column++
				if address := attribute(element, "", "r"); address != "" {
					column, _, err = excelize.CellNameToCoordinates(address)
					if err != nil {
						return nil, err
					}
				} else {
					implicit = true
				}
				if column > fill.Bounds.LastColumn && insertAt < 0 {
					insertAt = offset
				}
			} else if insertAt < 0 {
				insertAt = offset
			}
			if err := skipRawElement(records.decoder, records.input); err != nil {
				return nil, err
			}
			if element.Name.Local == "c" && column >= fill.Bounds.FirstColumn && column <= fill.Bounds.LastColumn {
				if replaceStart < 0 {
					replaceStart = offset
				}
				replaceEnd = records.decoder.InputOffset()
			} else if implicit && column > fill.Bounds.LastColumn {
				// Columns without r are relative to the preceding cell.
				// Preserve their coordinate across the replacement.
				address, err := excelize.CoordinatesToCellName(column, number)
				if err != nil {
					return nil, err
				}
				setXMLAttribute(&element, "r", address)
				explicitCells = append(explicitCells, xmlEdit{offset, headerEnd, xmlTag(element, headerEnd == records.decoder.InputOffset())})
			}
		}
	}
}

func (fill *TableFill) newRows(prefix string, first, last int) string {
	var rows strings.Builder
	name := qualified(xml.Name{Space: prefix, Local: "row"})
	for row := first; row <= min(last, fill.lastRow()); row++ {
		_, _ = fmt.Fprintf(&rows, "<%s r=\"%d\">%s</%s>", name, row, fill.cellsXML(prefix, row), name)
	}
	return rows.String()
}

func (fill *TableFill) cellsXML(prefix string, number int) string {
	index := number - fill.Bounds.FirstRow - 1
	if index < 0 || index >= len(fill.rows) {
		return ""
	}
	var result strings.Builder
	for i, cell := range fill.rows[index] {
		if cell.Formula == nil && cell.Type == "" && cell.Style == 0 {
			continue
		}
		address, _ := excelize.CoordinatesToCellName(fill.Bounds.FirstColumn+i, number)
		writeExcelCell(&result, prefix, address, cell)
	}
	return result.String()
}

func writeExcelCell(result *strings.Builder, prefix, address string, cell ExcelCell) {
	element := func(local string) string { return qualified(xml.Name{Space: prefix, Local: local}) }
	_, _ = fmt.Fprintf(result, "<%s r=\"%s\"", element("c"), address)
	if cell.Style != 0 {
		_, _ = fmt.Fprintf(result, " s=\"%d\"", cell.Style)
	}
	if cell.Type != "" {
		_, _ = fmt.Fprintf(result, " t=\"%s\"", cell.Type)
	}
	result.WriteByte('>')
	writeExcelCellValue(result, prefix, cell)
	result.WriteString("</" + element("c") + ">")
}

func writeExcelCellValue(result *strings.Builder, prefix string, cell ExcelCell) {
	element := func(local string) string { return qualified(xml.Name{Space: prefix, Local: local}) }
	switch {
	case cell.Formula != nil:
		name := element("f")
		result.WriteString("<" + name + ">")
		_ = xml.EscapeText(result, []byte(*cell.Formula))
		result.WriteString("</" + name + ">")
	case cell.Type == "inlineStr":
		inline, text := element("is"), element("t")
		result.WriteString("<" + inline + "><" + text + " xml:space=\"preserve\">")
		_ = xml.EscapeText(result, []byte(EncodeExcelText(cell.Value)))
		result.WriteString("</" + text + "></" + inline + ">")
	case cell.Type != "":
		name := element("v")
		result.WriteString("<" + name + ">")
		_ = xml.EscapeText(result, []byte(cell.Value))
		result.WriteString("</" + name + ">")
	}
}
