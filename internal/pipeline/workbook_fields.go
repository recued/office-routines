package pipeline

import (
	"context"
	"fmt"
	"os"
	"path/filepath"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"time"

	"github.com/xuri/excelize/v2"

	"officeroutines/internal/data"
	"officeroutines/internal/filescope"
	"officeroutines/internal/ooxml"
	"officeroutines/internal/staging"
)

type WorkbookField struct {
	Source      string `json:"source,omitempty"`
	Name        string `json:"name,omitempty"`
	Worksheet   string `json:"worksheet,omitempty"`
	Cell        string `json:"cell,omitempty"`
	Type        string `json:"type,omitempty"`
	Scale       int    `json:"scale,omitempty"`
	Interpolate bool   `json:"interpolate,omitempty"`
}

type WorkbookFields struct {
	Mappings []WorkbookField
	Values   map[string]string
	Source   data.Selection
	Row      int
}

const maxWorkbookFields = 128

var fieldPlaceholder = regexp.MustCompile(`\{\{([^{}\r\n]+)\}\}`)

type fieldInputs struct {
	values map[string]string
	format data.Format
	origin PreviewRow
}

func (fields WorkbookFields) read(ctx context.Context, reader *data.Reader, headers []string) (fieldInputs, error) {
	if fields.Source.Path == "" {
		for _, header := range headers {
			if _, ok := fields.Values[header]; !ok {
				return fieldInputs{}, fmt.Errorf("enter a value for template field %q", header)
			}
		}
		return fieldInputs{values: fields.Values}, nil
	}
	var result fieldInputs
	err := reader.ProjectSelection(ctx, fields.Source, headers, func(row int, values []string, format data.Format) error {
		physical := row + format.RowOffset
		if fields.Row != 0 && fields.Row != physical {
			return nil
		}
		if result.values != nil {
			return fmt.Errorf("choose a source row for the template fields")
		}
		result = fieldInputs{
			values: make(map[string]string, len(headers)), format: format,
			origin: PreviewRow{File: fields.Source.Path, Sheet: format.Sheet, Row: physical},
		}
		for i, header := range headers {
			result.values[header] = values[i]
		}
		return nil
	})
	if err == nil && result.values == nil {
		err = fmt.Errorf("the template field source has no data at the selected row")
	}
	return result, err
}

func (field WorkbookField) resolve(book *ooxml.Workbook) (sheet, address string, err error) {
	if field.Name != "" && field.Worksheet == "" && field.Cell == "" {
		return book.NamedCell(field.Name)
	}
	if field.Name != "" || field.Worksheet == "" || field.Cell == "" {
		return "", "", fmt.Errorf("choose a workbook-scoped name or a worksheet and single cell")
	}
	sheet, err = book.Sheet(field.Worksheet)
	if err != nil {
		return "", "", err
	}
	col, row, err := excelize.CellNameToCoordinates(strings.ReplaceAll(field.Cell, "$", ""))
	if err != nil {
		return "", "", err
	}
	address, err = excelize.CoordinatesToCellName(col, row)
	return sheet, address, err
}

func (fields WorkbookFields) plan(ctx context.Context, book *ooxml.Workbook, reader *data.Reader, area *staging.Area, preview *WorkbookPreview) ([]ooxml.WorkbookFieldEdit, error) {
	if len(fields.Mappings) == 0 || len(fields.Mappings) > maxWorkbookFields {
		return nil, fmt.Errorf("choose between 1 and %d template fields", maxWorkbookFields)
	}
	edits := make([]ooxml.WorkbookFieldEdit, len(fields.Mappings))
	bySheet := make(map[string][]string)
	for i, field := range fields.Mappings {
		sheet, address, err := field.resolve(book)
		if err != nil {
			return nil, fmt.Errorf("template field %d: %w", i+1, err)
		}
		if slices.Contains(bySheet[sheet], address) {
			return nil, fmt.Errorf("template field %s!%s is mapped twice", sheet, address)
		}
		edits[i].Sheet, edits[i].Address = sheet, address
		bySheet[sheet] = append(bySheet[sheet], address)
	}
	cells := make(map[string]map[string]ooxml.ExcelCell, len(bySheet))
	for sheet, addresses := range bySheet {
		values, err := book.ScalarValueTargets(ctx, sheet, addresses, area)
		if err != nil {
			return nil, fmt.Errorf("%s: %w", sheet, err)
		}
		cells[sheet] = values
	}
	var headers []string
	for i, field := range fields.Mappings {
		edit := &edits[i]
		edit.Before = cells[edit.Sheet][edit.Address]
		if edit.Before.Formula != nil {
			return nil, fmt.Errorf("template field %s!%s would replace a formula", edit.Sheet, edit.Address)
		}
		var required []string
		switch {
		case !field.Interpolate && strings.TrimSpace(field.Source) != "":
			required = []string{field.Source}
		case field.Interpolate && field.Source == "" && field.Type == "" && field.Scale == 0:
			for _, token := range fieldPlaceholder.FindAllStringSubmatch(edit.Before.Value, -1) {
				if name := strings.TrimSpace(token[1]); name != "" {
					required = append(required, name)
				}
			}
			if len(required) == 0 || !slices.Contains([]string{"s", "str", "inlineStr"}, edit.Before.Type) {
				return nil, fmt.Errorf("template field %s!%s needs text containing {{placeholders}}", edit.Sheet, edit.Address)
			}
		default:
			return nil, fmt.Errorf("template field %s!%s needs an input name or placeholder mode", edit.Sheet, edit.Address)
		}
		for _, name := range required {
			if !slices.Contains(headers, name) {
				headers = append(headers, name)
			}
		}
		if len(headers) > maxWorkbookFields {
			return nil, fmt.Errorf("template fields use more than %d distinct input names", maxWorkbookFields)
		}
	}
	input, err := fields.read(ctx, reader, headers)
	if err != nil {
		return nil, err
	}
	valueBytes := 0
	for i, field := range fields.Mappings {
		edit := &edits[i]
		var display string
		if field.Interpolate {
			display, err = interpolateWorkbookField(edit.Before.Value, input.values)
			edit.After = ooxml.ExcelCell{Type: "inlineStr", Value: display}
		} else {
			edit.After, display, err = field.excelValue(input.values[field.Source], input.format, book.Date1904)
		}
		if err != nil {
			return nil, fmt.Errorf("template field %s!%s: %w", edit.Sheet, edit.Address, err)
		}
		edit.After.Style = edit.Before.Style
		if err := ooxml.ValidateWorkbookFieldValue(edit.After); err != nil {
			return nil, fmt.Errorf("template field %s!%s: %w", edit.Sheet, edit.Address, err)
		}
		valueBytes += len(edit.After.Value)
		if valueBytes > maxWorkbookPatchBytes {
			return nil, fmt.Errorf("template fields exceed %d bytes", maxWorkbookPatchBytes)
		}
		if preview != nil {
			preview.addChange(input.origin, edit.Sheet, edit.Address, fieldPreviewText(edit.Before.Value), fieldPreviewText(display))
		}
	}
	if preview != nil {
		preview.FieldCells = len(edits)
	}
	return edits, nil
}

func interpolateWorkbookField(template string, values map[string]string) (string, error) {
	var result strings.Builder
	const maxBytes = 4 * 32_767
	end := 0
	for _, match := range fieldPlaceholder.FindAllStringSubmatchIndex(template, -1) {
		name := strings.TrimSpace(template[match[2]:match[3]])
		if name == "" {
			continue
		}
		value := values[name]
		if result.Len()+match[0]-end+len(value) > maxBytes {
			return "", fmt.Errorf("placeholder expansion exceeds Excel's cell limit")
		}
		result.WriteString(template[end:match[0]])
		result.WriteString(value)
		end = match[1]
	}
	result.WriteString(template[end:])
	return result.String(), nil
}

func fieldPreviewText(value string) string {
	const maxRunes = 192
	count := 0
	for index := range value {
		if count == maxRunes {
			return value[:index] + "…"
		}
		count++
	}
	return value
}

func (field WorkbookField) excelValue(raw string, format data.Format, date1904 bool) (ooxml.ExcelCell, string, error) {
	kind := field.Type
	if kind == "" {
		kind = "text"
	}
	column := Column{Name: field.Source, Type: kind, Scale: field.Scale, Nullable: true}
	if err := checkColumns([]Column{column}); err != nil {
		return ooxml.ExcelCell{}, "", err
	}
	value, err := column.parse(raw, format)
	if err != nil || value == nil {
		return ooxml.ExcelCell{}, "", err
	}
	display := column.text(value)
	cell := ooxml.ExcelCell{Type: "inlineStr", Value: display}
	switch kind {
	case "decimal", "integer":
		if value.(int64) < -excelIntegerLimit || value.(int64) > excelIntegerLimit {
			return ooxml.ExcelCell{}, "", fmt.Errorf("%q exceeds Excel's 15-digit numeric precision", field.Source)
		}
		cell.Type = "n"
	case "boolean":
		cell.Type, cell.Value = "b", strconv.FormatInt(value.(int64), 10)
	case "date":
		day, err := time.Parse(time.DateOnly, display)
		if err != nil {
			return ooxml.ExcelCell{}, "", err
		}
		epoch := time.Date(1899, 12, 31, 0, 0, 0, 0, time.UTC)
		if date1904 {
			epoch = time.Date(1904, 1, 1, 0, 0, 0, 0, time.UTC)
		}
		serial := (day.Unix() - epoch.Unix()) / 86400
		if serial < 0 {
			return ooxml.ExcelCell{}, "", fmt.Errorf("%q is before the template workbook's date system", field.Source)
		}
		if !date1904 && serial >= 60 {
			serial++
		}
		cell.Type, cell.Value = "n", strconv.FormatInt(serial, 10)
	}
	return cell, display, nil
}

// FillWorkbookFields creates a checked XLSX or returns its field preview
// when called without a destination.
func FillWorkbookFields(ctx context.Context, reader *data.Reader, base, dest string, fields WorkbookFields, preview *WorkbookPreview) (Result, error) {
	settings, err := (Storage{}).normalized()
	if err != nil {
		return Result{}, err
	}
	area, err := staging.New("", settings.DiskBytes)
	if err != nil {
		return Result{}, err
	}
	defer area.Close()
	err = withFillTemplate(ctx, base, func(book *ooxml.Workbook) error {
		edits, err := fields.plan(ctx, book, reader, area, preview)
		if err != nil {
			return err
		}
		if preview != nil {
			preview.InputRows = 1
			return nil
		}
		return book.WriteFields(ctx, dest, edits, area)
	})
	return Result{Rows: 1, Files: 1, SourceReads: reader.Stats.SourceReads, ScratchPeakBytes: area.Peak()}, err
}

func withFillTemplate(ctx context.Context, base string, process func(*ooxml.Workbook) error) error {
	base, err := filescope.Source(ctx, base)
	if err != nil {
		return err
	}
	info, err := os.Stat(base)
	if err != nil {
		return err
	}
	if !info.Mode().IsRegular() {
		return fmt.Errorf("the template must be a saved XLSX file")
	}
	file, err := os.Open(base)
	if err != nil {
		return err
	}
	defer file.Close()
	opened, err := file.Stat()
	if err != nil {
		return err
	}
	if !sameTemplateVersion(info, opened) {
		return fmt.Errorf("the template changed while opening it")
	}
	book, err := ooxml.OpenWorkbook(file, info.Size())
	if err != nil {
		return err
	}
	defer book.Close()
	if err := process(book); err != nil {
		return err
	}
	current, err := os.Stat(base)
	if err != nil {
		return err
	}
	if !sameTemplateVersion(info, current) {
		return fmt.Errorf("the template changed during the fill")
	}
	return nil
}

func sameTemplateVersion(a, b os.FileInfo) bool {
	return os.SameFile(a, b) && a.Size() == b.Size() && a.ModTime().Equal(b.ModTime())
}

func checkFieldTableOverlap(fill *ooxml.TableFill, fields []ooxml.WorkbookFieldEdit) error {
	for _, field := range fields {
		if field.Sheet != fill.Table.Sheet {
			continue
		}
		col, row, err := excelize.CellNameToCoordinates(field.Address)
		if err != nil {
			return err
		}
		bounds := fill.Bounds
		if col >= bounds.FirstColumn && col <= bounds.LastColumn && row >= bounds.FirstRow && row <= bounds.LastRow+fill.Table.Totals {
			return fmt.Errorf("the filled table would overlap template field %s!%s", field.Sheet, field.Address)
		}
	}
	return nil
}

func writeWorkbookFill(ctx context.Context, fill *ooxml.TableFill, fields []ooxml.WorkbookFieldEdit, dest string, area *staging.Area) error {
	if len(fields) == 0 {
		return fill.Write(ctx, dest, area)
	}
	intermediate := filepath.Join(filepath.Dir(dest), ".ofrt-filled-table.xlsx")
	if err := fill.Write(ctx, intermediate, area); err != nil {
		return err
	}
	defer os.Remove(intermediate)
	if err := withFillTemplate(ctx, intermediate, func(book *ooxml.Workbook) error {
		return book.WriteFields(ctx, dest, fields, area)
	}); err != nil {
		return err
	}
	return fill.Verify(ctx, dest, area)
}
