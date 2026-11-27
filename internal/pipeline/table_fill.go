package pipeline

import (
	"context"
	"fmt"
	"os"
	"path/filepath"

	"github.com/xuri/excelize/v2"

	"officeroutines/internal/filescope"
	"officeroutines/internal/ooxml"
)

func (run *engine) fillWorkbook(ctx context.Context, table relation, root, stage string, output Output, preview *WorkbookPreview) (count int, err error) {
	target := *output.Update
	if len(target.Keys) != 0 || len(target.ImageColumns) != 0 {
		return 0, fmt.Errorf("template fill takes mapped values without keys or image mappings")
	}
	loaded := table
	if preview != nil {
		table.columns = table.columns[:len(table.columns)-previewOriginColumns]
	}
	headers, err := workbookHeaders(table, target.Columns)
	if err != nil {
		return 0, err
	}
	if len(headers) == 0 {
		return 0, fmt.Errorf("choose columns to fill")
	}
	var rows [][]ooxml.ExcelCell
	var origins []PreviewRow
	valueBytes := 0
	err = run.readRows(ctx, loaded, "_ord", func(values []any) error {
		if len(rows) >= maxWorkbookPatchCells/len(headers) {
			return fmt.Errorf("template fill exceeds the %d-cell table update limit", maxWorkbookPatchCells)
		}
		if preview != nil {
			var origin PreviewRow
			values, origin = previewInputRow(root, values)
			origins = append(origins, origin)
		}
		row := make([]ooxml.ExcelCell, len(values))
		for i, value := range values {
			if value == nil {
				continue
			}
			column := table.columns[i]
			row[i].Value = column.text(value)
			switch savedCellType(column, value) {
			case "number":
				row[i].Type = "n"
			case "boolean":
				row[i].Type = "b"
				row[i].Value = "0"
				if value.(int64) != 0 {
					row[i].Value = "1"
				}
			default:
				row[i].Type = "inlineStr"
			}
			valueBytes += len(row[i].Value)
		}
		if valueBytes > maxWorkbookPatchBytes {
			return fmt.Errorf("template fill input exceeds %d bytes", maxWorkbookPatchBytes)
		}
		rows = append(rows, row)
		return nil
	})
	if err != nil {
		return 0, err
	}
	base := target.Path
	if !filepath.IsAbs(base) {
		base = filepath.Join(root, base)
	}
	base, err = filescope.Source(ctx, base)
	if err != nil {
		return 0, err
	}
	info, err := os.Stat(base)
	if err != nil {
		return 0, err
	}
	if !info.Mode().IsRegular() {
		return 0, fmt.Errorf("the template must be a saved XLSX file")
	}
	file, err := os.Open(base)
	if err != nil {
		return 0, err
	}
	defer file.Close()
	book, err := ooxml.OpenWorkbook(file, info.Size())
	if err != nil {
		return 0, err
	}
	defer book.Close()
	fill, err := book.PlanTableFill(ctx, target.Table, target.Sheet, headers, rows, run.store.area, maxWorkbookPatchCells)
	if err != nil {
		return 0, err
	}
	if preview != nil {
		previous, result := fill.PreviousRows, len(rows)
		preview.PreviousRows, preview.ResultRows = &previous, &result
		preview.InputRows = result
		for i, row := range rows {
			for j, value := range row {
				address, _ := excelize.CoordinatesToCellName(fill.InputColumns[j], fill.Bounds.FirstRow+i+1)
				preview.addChange(origins[i], fill.Table.Sheet, address, "", value.Value)
			}
		}
	} else if err := fill.Write(ctx, filepath.Join(stage, output.File), run.store.area); err != nil {
		return 0, err
	}
	current, err := os.Stat(base)
	if err != nil {
		return 0, err
	}
	if !os.SameFile(info, current) || info.Size() != current.Size() || !info.ModTime().Equal(current.ModTime()) {
		return 0, fmt.Errorf("the template changed during the fill")
	}
	return len(rows), nil
}
