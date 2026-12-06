package ooxml

import (
	"cmp"
	"context"
	"encoding/xml"
	"errors"
	"fmt"
	"io"
	"os"
	"slices"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"

	"officeroutines/internal/staging"
)

type WorkbookFieldEdit struct {
	Sheet, Address string
	Before, After  ExcelCell
}

type fieldCell struct {
	WorkbookFieldEdit
	row, col int
}

func ValidateWorkbookFieldValue(cell ExcelCell) error {
	return checkFillValue(cell)
}

// WriteFields edits just the field cells and recalculation metadata. The
// destination is a staging file that must pass readback before publication.
func (book *Workbook) WriteFields(ctx context.Context, dest string, fields []WorkbookFieldEdit, area *staging.Area) error {
	bySheet := make(map[string][]fieldCell)
	for _, field := range fields {
		col, row, err := excelize.CellNameToCoordinates(field.Address)
		if err != nil {
			return err
		}
		bySheet[field.Sheet] = append(bySheet[field.Sheet], fieldCell{field, row, col})
	}
	parts := make(map[string][]xmlEdit, len(bySheet)+1)
	for name, cells := range bySheet {
		sheet, err := book.worksheet(name)
		if err != nil {
			return err
		}
		slices.SortFunc(cells, func(a, b fieldCell) int {
			if a.row != b.row {
				return cmp.Compare(a.row, b.row)
			}
			return cmp.Compare(a.col, b.col)
		})
		parts[sheet.part], err = book.fieldSheetEdits(ctx, sheet, cells)
		if err != nil {
			return fmt.Errorf("write fields on %s: %w", name, err)
		}
	}
	removed, err := book.planRecalculation(parts)
	if err != nil {
		return err
	}
	out, err := os.OpenFile(dest, os.O_WRONLY|os.O_CREATE|os.O_EXCL, 0o600)
	if err != nil {
		return err
	}
	err = writeEditedWorkbook(ctx, book.doc, out, parts, removed)
	if err := errors.Join(err, out.Close()); err != nil {
		return err
	}
	return verifyWorkbookFields(ctx, dest, bySheet, area)
}

func verifyWorkbookFields(ctx context.Context, dest string, bySheet map[string][]fieldCell, area *staging.Area) error {
	file, err := os.Open(dest)
	if err != nil {
		return err
	}
	defer file.Close()
	info, err := file.Stat()
	if err != nil {
		return err
	}
	book, err := OpenWorkbook(file, info.Size())
	if err != nil {
		return err
	}
	defer book.Close()
	for sheet, cells := range bySheet {
		addresses := make([]string, len(cells))
		for i, cell := range cells {
			addresses[i] = cell.Address
		}
		actual, err := book.ScalarValueTargets(ctx, sheet, addresses, area)
		if err != nil {
			return err
		}
		for _, cell := range cells {
			got, ok := actual[cell.Address]
			if !ok || got != cell.After {
				return fmt.Errorf("template field %s!%s did not verify", sheet, cell.Address)
			}
		}
	}
	return nil
}

func (book *Workbook) fieldSheetEdits(ctx context.Context, sheet worksheet, fields []fieldCell) ([]xmlEdit, error) {
	reader, err := book.doc.parts[sheet.part].Open()
	if err != nil {
		return nil, err
	}
	defer reader.Close()
	records := newXMLRecords(reader)
	var edits []xmlEdit
	depth := 0
	hasData := false
	for {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		start := records.decoder.InputOffset()
		records.input.Reset()
		token, err := records.decoder.RawToken()
		if errors.Is(err, io.EOF) && hasData {
			return edits, nil
		}
		if err != nil {
			return nil, err
		}
		switch tag := token.(type) {
		case xml.StartElement:
			if depth == 1 {
				switch tag.Name.Local {
				case "dimension":
					bounds, err := (ExcelTable{Range: attribute(tag, "", "ref")}).Bounds()
					if err != nil {
						return nil, err
					}
					expanded := bounds
					for _, field := range fields {
						expanded.FirstRow = min(expanded.FirstRow, field.row)
						expanded.LastRow = max(expanded.LastRow, field.row)
						expanded.FirstColumn = min(expanded.FirstColumn, field.col)
						expanded.LastColumn = max(expanded.LastColumn, field.col)
					}
					if expanded != bounds {
						setXMLAttribute(&tag, "ref", tableRange(expanded, 0))
						if err := skipRawElement(records.decoder, records.input); err != nil {
							return nil, err
						}
						edits = append(edits, xmlEdit{start, records.decoder.InputOffset(), xmlTag(tag, true)})
						continue
					}
				case "sheetData":
					rows, err := editFieldRows(ctx, records, tag, start, fields)
					if err != nil {
						return nil, err
					}
					hasData = true
					edits = append(edits, rows...)
					continue
				}
			}
			depth++
		case xml.EndElement:
			depth--
		}
	}
}

func editFieldRows(ctx context.Context, records xmlRecords, data xml.StartElement, start int64, fields []fieldCell) ([]xmlEdit, error) {
	dataStartEnd := records.decoder.InputOffset()
	var edits []xmlEdit
	last := 0
	for {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		offset := records.decoder.InputOffset()
		records.input.Reset()
		token, err := records.decoder.RawToken()
		if err != nil {
			return nil, err
		}
		switch tag := token.(type) {
		case xml.EndElement:
			var rows strings.Builder
			writeFieldRows(&rows, data.Name.Space, fields)
			if len(fields) == 0 {
				return edits, nil
			}
			if dataStartEnd == records.decoder.InputOffset() {
				return []xmlEdit{{start, dataStartEnd, xmlTag(data, false) + rows.String() + "</" + qualified(data.Name) + ">"}}, nil
			}
			return append(edits, xmlEdit{offset, offset, rows.String()}), nil
		case xml.StartElement:
			if tag.Name.Local != "row" {
				if err := skipRawElement(records.decoder, records.input); err != nil {
					return nil, err
				}
				continue
			}
			number := last + 1
			if raw := attribute(tag, "", "r"); raw != "" {
				number, err = strconv.Atoi(raw)
				if err != nil || number <= last {
					return nil, fmt.Errorf("invalid worksheet row %q", raw)
				}
			}
			last = number
			end := 0
			for end < len(fields) && fields[end].row < number {
				end++
			}
			if end > 0 {
				var rows strings.Builder
				writeFieldRows(&rows, data.Name.Space, fields[:end])
				edits = append(edits, xmlEdit{offset, offset, rows.String()})
				fields = fields[end:]
			}
			end = 0
			for end < len(fields) && fields[end].row == number {
				end++
			}
			if end == 0 {
				if err := skipRawElement(records.decoder, records.input); err != nil {
					return nil, err
				}
				continue
			}
			rowEdits, err := editFieldRow(records, tag, offset, fields[:end])
			if err != nil {
				return nil, err
			}
			edits = append(edits, rowEdits...)
			fields = fields[end:]
		}
	}
}

func writeFieldRows(out *strings.Builder, prefix string, fields []fieldCell) {
	name := qualified(xml.Name{Space: prefix, Local: "row"})
	for len(fields) > 0 {
		number := fields[0].row
		fmt.Fprintf(out, "<%s r=\"%d\">", name, number)
		for len(fields) > 0 && fields[0].row == number {
			writeExcelCell(out, prefix, fields[0].Address, fields[0].After)
			fields = fields[1:]
		}
		out.WriteString("</" + name + ">")
	}
}

func editFieldRow(records xmlRecords, row xml.StartElement, start int64, fields []fieldCell) ([]xmlEdit, error) {
	startEnd := records.decoder.InputOffset()
	row.Attr = slices.DeleteFunc(row.Attr, func(attr xml.Attr) bool { return attr.Name == (xml.Name{Local: "spans"}) })
	edits := []xmlEdit{{start, startEnd, xmlTag(row, false)}}
	column := 0
	for {
		offset := records.decoder.InputOffset()
		records.input.Reset()
		token, err := records.decoder.RawToken()
		if err != nil {
			return nil, err
		}
		var cells strings.Builder
		switch tag := token.(type) {
		case xml.EndElement:
			for _, field := range fields {
				writeExcelCell(&cells, row.Name.Space, field.Address, field.After)
			}
			if startEnd == records.decoder.InputOffset() {
				edits[0].replacement += cells.String() + "</" + qualified(row.Name) + ">"
			} else if cells.Len() != 0 {
				edits = append(edits, xmlEdit{offset, offset, cells.String()})
			}
			return edits, nil
		case xml.StartElement:
			limit := excelize.MaxColumns + 1
			if tag.Name.Local == "c" {
				column++
				if address := attribute(tag, "", "r"); address != "" {
					column, _, err = excelize.CellNameToCoordinates(address)
					if err != nil {
						return nil, err
					}
				}
				limit = column
			}
			for len(fields) > 0 && fields[0].col < limit {
				writeExcelCell(&cells, row.Name.Space, fields[0].Address, fields[0].After)
				fields = fields[1:]
			}
			if err := skipRawElement(records.decoder, records.input); err != nil {
				return nil, err
			}
			end := offset
			if len(fields) > 0 && fields[0].col == limit {
				if attribute(tag, "", "cm") != "" {
					return nil, fmt.Errorf("template field %s contains cell metadata", fields[0].Address)
				}
				cell := fields[0].After
				setXMLAttribute(&tag, "r", fields[0].Address)
				if cell.Type == "" {
					tag.Attr = slices.DeleteFunc(tag.Attr, func(attr xml.Attr) bool { return attr.Name == (xml.Name{Local: "t"}) })
				} else {
					setXMLAttribute(&tag, "t", cell.Type)
				}
				cells.WriteString(xmlTag(tag, false))
				writeExcelCellValue(&cells, tag.Name.Space, cell)
				cells.WriteString("</" + qualified(tag.Name) + ">")
				fields = fields[1:]
				end = records.decoder.InputOffset()
			}
			if cells.Len() != 0 {
				edits = append(edits, xmlEdit{offset, end, cells.String()})
			}
		}
	}
}
