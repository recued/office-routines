package ooxml

import (
	"context"
	"encoding/xml"
	"errors"
	"fmt"
	"io"
	"strconv"
	"strings"
	"unicode/utf16"

	"github.com/xuri/excelize/v2"
	"golang.org/x/net/html/charset"

	"officeroutines/internal/staging"
)

type xmlRecords struct {
	input   *staging.RecordReader
	decoder *xml.Decoder
}

func newXMLRecords(reader io.Reader) xmlRecords {
	input := staging.NewRecordReader(reader)
	decoder := xml.NewDecoder(input)
	decoder.CharsetReader = charset.NewReaderLabel
	return xmlRecords{input: input, decoder: decoder}
}

func (records xmlRecords) token() (xml.Token, error) {
	records.input.Reset()
	return records.decoder.Token()
}

func (records xmlRecords) element(value any, element xml.StartElement) error {
	records.input.Reset()
	return records.decoder.DecodeElement(value, &element)
}

type excelText struct {
	Plain string   `xml:"t"`
	Runs  []string `xml:"r>t"`
}

func (text excelText) value() string {
	if len(text.Runs) == 0 {
		return decodeExcelText(text.Plain)
	}
	return decodeExcelText(text.Plain + strings.Join(text.Runs, ""))
}

func decodeExcelText(value string) string {
	if !strings.Contains(value, "_x") {
		return value
	}
	var result strings.Builder
	for {
		start := strings.Index(value, "_x")
		if start < 0 {
			result.WriteString(value)
			return result.String()
		}
		result.WriteString(value[:start])
		value = value[start:]
		letter, ok := escapedRune(value)
		if !ok {
			result.WriteString(value[:2])
			value = value[2:]
			continue
		}
		value = value[7:]
		if letter >= 0xD800 && letter <= 0xDBFF {
			if low, ok := escapedRune(value); ok && low >= 0xDC00 && low <= 0xDFFF {
				letter = utf16.DecodeRune(letter, low)
				value = value[7:]
			}
		}
		result.WriteRune(letter)
	}
}

func escapedRune(value string) (rune, bool) {
	if len(value) < 7 || value[0:2] != "_x" || value[6] != '_' {
		return 0, false
	}
	code, err := strconv.ParseUint(value[2:6], 16, 16)
	return rune(code), err == nil
}

// EncodeExcelText escapes literal escape sequences and characters that cannot
// appear in XML 1.0. XML attribute and text escaping is a separate step.
func EncodeExcelText(value string) string {
	var escaped strings.Builder
	start := 0
	for index, character := range value {
		switch {
		case character == '_':
			if _, ok := escapedRune(value[index:]); ok {
				escaped.WriteString(value[start:index])
				escaped.WriteString("_x005F_")
				start = index + 1
			}
		case character < ' ' && character != '\t' && character != '\n' && character != '\r':
			escaped.WriteString(value[start:index])
			fmt.Fprintf(&escaped, "_x%04X_", character)
			start = index + 1
		case character == 0xfffe || character == 0xffff:
			escaped.WriteString(value[start:index])
			fmt.Fprintf(&escaped, "_x%04X_", character)
			start = index + 3
		}
	}
	if start == 0 {
		return value
	}
	escaped.WriteString(value[start:])
	return escaped.String()
}

type excelRow struct {
	Index int              `xml:"r,attr"`
	Cells []serializedCell `xml:"c"`
}

type serializedCell struct {
	Address       string        `xml:"r,attr"`
	Type          string        `xml:"t,attr"`
	Style         int           `xml:"s,attr"`
	CellMetadata  int           `xml:"cm,attr"`
	ValueMetadata int           `xml:"vm,attr"`
	Value         string        `xml:"v"`
	Inline        *excelText    `xml:"is"`
	Formula       *savedFormula `xml:"f"`
}

type savedFormula struct {
	Text string `xml:",chardata"`
	Type string `xml:"t,attr"`
	Ref  string `xml:"ref,attr"`
}

type ExcelCell struct {
	Value         string
	Type          string
	Style         int
	CellMetadata  int
	ValueMetadata int
	Formula       *string
	FormulaType   string
	FormulaRef    string
}

// Rows streams one worksheet and emits blank rows for gaps in its coordinates.
func (book *Workbook) Rows(ctx context.Context, name string, area *staging.Area, visit func(int, []string) error) error {
	return book.scanRows(ctx, name, func(row excelRow) error {
		var values []string
		if err := book.rowCells(ctx, row, area, func(column int, cell ExcelCell) {
			if cell.Value != "" || cell.Formula != nil {
				values = append(values, make([]string, column-len(values)-1)...)
				values = append(values, cell.Value)
			}
		}); err != nil {
			return err
		}
		return visit(row.Index, values)
	}, nil)
}

// Cells streams saved values along with the cell type, style, and formula.
func (book *Workbook) Cells(ctx context.Context, name string, area *staging.Area, visit func(int, []ExcelCell) error) error {
	return book.scanRows(ctx, name, func(row excelRow) error {
		var values []ExcelCell
		if err := book.rowCells(ctx, row, area, func(column int, cell ExcelCell) {
			values = append(values, make([]ExcelCell, column-len(values)-1)...)
			values = append(values, cell)
		}); err != nil {
			return err
		}
		return visit(row.Index, values)
	}, nil)
}

func (book *Workbook) scanRows(ctx context.Context, name string, visit func(excelRow) error, merge func(string) error) error {
	sheet, err := book.worksheet(name)
	if err != nil {
		return err
	}
	content, err := book.doc.parts[sheet.part].Open()
	if err != nil {
		return err
	}
	defer content.Close()
	xmlFile := newXMLRecords(content)
	last := 0
	var sheetData bool
	for {
		if err := ctx.Err(); err != nil {
			return err
		}
		token, err := xmlFile.token()
		if errors.Is(err, io.EOF) {
			return nil
		}
		if err != nil {
			return err
		}
		switch element := token.(type) {
		case xml.StartElement:
			switch element.Name.Local {
			case "sheetData":
				sheetData = true
			case "mergeCell":
				if merge != nil {
					for _, attr := range element.Attr {
						if attr.Name.Local == "ref" {
							if err := merge(attr.Value); err != nil {
								return err
							}
						}
					}
				}
			case "row":
				if !sheetData {
					continue
				}
				var row excelRow
				if err := xmlFile.element(&row, element); err != nil {
					return fmt.Errorf("worksheet row after %d: %w", last, err)
				}
				if row.Index == 0 {
					row.Index = last + 1
				}
				if row.Index <= last || row.Index > excelize.TotalRows {
					return fmt.Errorf("invalid worksheet row %d", row.Index)
				}
				for last++; last < row.Index; last++ {
					if err := visit(excelRow{Index: last}); err != nil {
						return fmt.Errorf("row %d: %w", last, err)
					}
				}
				if err := visit(row); err != nil {
					return fmt.Errorf("row %d: %w", last, err)
				}
			}
		case xml.EndElement:
			if element.Name.Local == "sheetData" {
				sheetData = false
			}
		}
	}
}

func (book *Workbook) rowCells(ctx context.Context, row excelRow, area *staging.Area, visit func(int, ExcelCell)) error {
	column := 0
	bytes := 0
	for _, cell := range row.Cells {
		next := column + 1
		if cell.Address != "" {
			addressColumn, addressRow, err := excelize.CellNameToCoordinates(cell.Address)
			if err != nil {
				return err
			}
			if addressRow != row.Index || addressColumn <= column {
				return fmt.Errorf("invalid or unordered cell %s", cell.Address)
			}
			next = addressColumn
		}
		if next > excelize.MaxColumns {
			return fmt.Errorf("worksheet exceeds Excel's column limit")
		}
		column = next
		value := cell.Value
		switch cell.Type {
		case "s":
			if value != "" {
				index, err := strconv.Atoi(strings.TrimSpace(value))
				if err != nil {
					return fmt.Errorf("invalid shared string index %q", value)
				}
				value, err = book.sharedValue(ctx, index, area)
				if err != nil {
					return err
				}
			}
		case "inlineStr":
			if cell.Inline != nil {
				value = cell.Inline.value()
			}
		}
		bytes += len(value)
		if bytes > staging.RecordBytes {
			return fmt.Errorf("expanded Excel row exceeds %d bytes", staging.RecordBytes)
		}
		result := ExcelCell{Value: value, Type: cell.Type, Style: cell.Style, CellMetadata: cell.CellMetadata, ValueMetadata: cell.ValueMetadata}
		if cell.Formula != nil {
			result.Formula = &cell.Formula.Text
			result.FormulaType, result.FormulaRef = cell.Formula.Type, cell.Formula.Ref
		}
		visit(column, result)
	}
	return nil
}
