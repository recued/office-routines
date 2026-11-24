package pipeline

import (
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"slices"
	"strings"

	"github.com/xuri/excelize/v2"
	"officerelay/internal/data"
	"officerelay/internal/officecli"
	"officerelay/internal/ooxml"
)

const (
	maxWorkbookPatchCells = 20_000
	maxWorkbookPatchBytes = 8 << 20
)

func outputColumns(table relation, mappings map[string]string, keys []string) ([]string, []int, error) {
	headers, err := headerMap(table.columns, mappings)
	if err != nil {
		return nil, nil, err
	}
	seen := make(map[string]bool)
	for _, header := range headers {
		key := strings.ToLower(header)
		if seen[key] || strings.TrimSpace(key) == "" {
			return nil, nil, fmt.Errorf("each output column requires a distinct target header")
		}
		seen[key] = true
	}
	var indexes []int
	for _, key := range keys {
		index, err := table.column(key)
		if err != nil {
			return nil, nil, err
		}
		if slices.Contains(indexes, index) {
			return nil, nil, fmt.Errorf("key column %q is listed twice", key)
		}
		indexes = append(indexes, index)
	}
	if len(indexes) == 0 || len(indexes) >= len(headers) {
		return nil, nil, fmt.Errorf("table update needs key columns and at least one value column")
	}
	return headers, indexes, nil
}

type workbookChange struct {
	values []any
	row    int
	styles []int
}

func (run *engine) patchWorkbook(ctx context.Context, table relation, root, stage string, output Output) (int, error) {
	target := *output.Update
	if !baseName(output.File) || !strings.EqualFold(filepath.Ext(output.File), ".xlsx") ||
		output.Folder != "" || output.Format != "" || len(output.SplitBy) > 0 ||
		!strings.EqualFold(filepath.Ext(target.Path), ".xlsx") || strings.TrimSpace(target.Table) == "" {
		return 0, fmt.Errorf("a saved table update needs an XLSX template, named table, and new XLSX output")
	}
	headers, keys, err := outputColumns(table, target.Columns, target.Keys)
	if err != nil {
		return 0, err
	}
	changes := make(map[string]*workbookChange)
	totalBytes := 0
	if err := run.readRows(ctx, table, "_ord", func(row []any) error {
		if len(changes) >= maxWorkbookPatchCells/len(headers) {
			return fmt.Errorf("saved table update exceeds the %d-cell batch limit", maxWorkbookPatchCells)
		}
		key := changeKey(row, keys)
		if key == "" || changes[key] != nil {
			return fmt.Errorf("saved table update contains an empty or duplicate key")
		}
		encoded, err := json.Marshal(row)
		if err != nil {
			return err
		}
		totalBytes += len(encoded) + 1
		if totalBytes > maxWorkbookPatchBytes {
			return fmt.Errorf("saved table update input exceeds %d bytes", maxWorkbookPatchBytes)
		}
		changes[key] = &workbookChange{values: slices.Clone(row), styles: make([]int, len(headers))}
		return nil
	}); err != nil {
		return 0, err
	}
	if len(changes) == 0 {
		return 0, fmt.Errorf("saved table update has no rows")
	}
	template := target.Path
	if !filepath.IsAbs(template) {
		template = filepath.Join(root, template)
	}
	file := filepath.Join(stage, output.File)
	if err := data.CopySaved(template, file); err != nil {
		return 0, err
	}
	var edits []officecli.Edit
	matched := 0
	before, columns, err := run.visitTargetTable(ctx, file, target, headers, func(number int, sheet string, positions []int, fields []ooxml.ExcelCell, format data.Format) error {
		change, err := targetChange(changes, table, keys, fields, format)
		if err != nil || change == nil {
			return err
		}
		if change.row != 0 {
			return fmt.Errorf("saved table has more than one row for an update key")
		}
		change.row = number
		matched++
		for i, value := range change.values {
			if slices.Contains(keys, i) {
				continue
			}
			address, err := excelize.CoordinatesToCellName(positions[i], number)
			if err != nil {
				return err
			}
			if fields[i].Formula != nil {
				return fmt.Errorf("saved table update would replace the formula at %s", address)
			}
			change.styles[i] = fields[i].Style
			edits = append(edits, officecli.Edit{Command: "set", Path: "/" + sheet + "/" + address,
				Props: savedCellProperties(table.columns[i], value)})
		}
		return nil
	})
	if err != nil {
		return 0, err
	}
	if matched != len(changes) {
		return 0, fmt.Errorf("saved target table is missing %d update keys", len(changes)-matched)
	}
	if err := run.office.Batch(ctx, file, edits); err != nil {
		return 0, err
	}
	verified := 0
	after, actualColumns, err := run.visitTargetTable(ctx, file, target, headers, func(number int, _ string, _ []int, fields []ooxml.ExcelCell, format data.Format) error {
		change, err := targetChange(changes, table, keys, fields, format)
		if err != nil || change == nil {
			return err
		}
		if number != change.row {
			return fmt.Errorf("an update key moved in the saved target table")
		}
		for i, expected := range change.values {
			if slices.Contains(keys, i) {
				continue
			}
			if !matchesSavedCell(table.columns[i], expected, fields[i], change.styles[i], format) {
				return fmt.Errorf("saved value, type, or style differs in column %q", headers[i])
			}
		}
		verified++
		return nil
	})
	if err != nil {
		return 0, fmt.Errorf("verify workbook update: %w", err)
	}
	if before != after || !slices.Equal(columns, actualColumns) || verified != len(changes) {
		return 0, fmt.Errorf("saved table shape or update keys differ after writing")
	}
	return verified, nil
}

func changeKey(row []any, indexes []int) string {
	fields := make([]any, len(indexes))
	for i, index := range indexes {
		value := row[index]
		if value == nil || value == "" {
			return ""
		}
		fields[i] = value
	}
	encoded, _ := json.Marshal(fields) // Pipeline keys hold only strings and integers.
	return string(encoded)
}

func targetChange(changes map[string]*workbookChange, table relation, keys []int, fields []ooxml.ExcelCell, format data.Format) (*workbookChange, error) {
	values := make([]any, len(fields))
	for _, index := range keys {
		if fields[index].Value == "" {
			return nil, nil
		}
		value, err := table.columns[index].parse(fields[index].Value, format)
		if err != nil {
			return nil, err
		}
		values[index] = value
	}
	return changes[changeKey(values, keys)], nil
}

func savedCellProperties(column Column, value any) map[string]any {
	if value == nil {
		return map[string]any{"clear": true}
	}
	return map[string]any{"value": column.text(value), "type": savedCellType(column, value)}
}

func savedCellType(column Column, value any) string {
	switch column.Type {
	case "integer", "decimal":
		integer := value.(int64)
		if integer >= -excelIntegerLimit && integer <= excelIntegerLimit {
			return "number"
		}
	case "boolean":
		return "boolean"
	}
	return "string"
}

func matchesSavedCell(column Column, expected any, actual ooxml.ExcelCell, style int, format data.Format) bool {
	if actual.Formula != nil || actual.Style != style {
		return false
	}
	if expected == nil || expected == "" {
		return actual.Value == ""
	}
	var kind string
	switch actual.Type {
	case "", "n":
		kind = "number"
	case "s", "inlineStr", "str":
		kind = "string"
	case "b":
		kind = "boolean"
	}
	parsed, err := column.parse(actual.Value, format)
	return err == nil && parsed == expected && kind == savedCellType(column, expected)
}

func (run *engine) visitTargetTable(ctx context.Context, file string, target WorkbookTarget, headers []string,
	visit func(int, string, []int, []ooxml.ExcelCell, data.Format) error) (table ooxml.ExcelTable, positions []int, err error) {
	source, err := os.Open(file)
	if err != nil {
		return table, nil, err
	}
	defer source.Close()
	info, err := source.Stat()
	if err != nil {
		return table, nil, err
	}
	workbook, err := ooxml.OpenWorkbook(source, info.Size())
	if err != nil {
		return table, nil, err
	}
	defer func() { err = errors.Join(err, workbook.Close()) }()
	table, err = workbook.Table(target.Sheet, target.Table)
	if err != nil {
		return table, nil, err
	}
	window, err := table.Bounds()
	if err != nil {
		return table, nil, err
	}
	format := data.Format{Workbook: true, Date1904: workbook.Date1904}
	fields := make([]ooxml.ExcelCell, len(headers))
	err = workbook.Cells(ctx, table.Sheet, run.store.area, func(number int, cells []ooxml.ExcelCell) error {
		if number == window.FirstRow {
			indexes := make(map[string]int)
			for index := window.FirstColumn; index <= min(window.LastColumn, len(cells)); index++ {
				header := cells[index-1].Value
				if indexes[header] != 0 {
					return fmt.Errorf("duplicate target table header %q", header)
				}
				indexes[header] = index
			}
			for _, header := range headers {
				index := indexes[header]
				if index == 0 {
					return fmt.Errorf("missing target table header %q", header)
				}
				positions = append(positions, index)
			}
		}
		if number <= window.FirstRow || number > window.LastRow {
			return nil
		}
		for i, index := range positions {
			fields[i] = ooxml.ExcelCell{}
			if index <= len(cells) {
				fields[i] = cells[index-1]
			}
		}
		return visit(number, table.Sheet, positions, fields, format)
	})
	if err == nil && len(positions) == 0 {
		err = fmt.Errorf("target table header row is missing")
	}
	return table, positions, err
}
