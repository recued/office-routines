package ooxml

import (
	"context"
	"fmt"

	"github.com/xuri/excelize/v2"

	"officeroutines/internal/staging"
)

// ScalarFormulaTargets checks the destinations in one worksheet scan.
func (book *Workbook) ScalarFormulaTargets(ctx context.Context, name string, addresses []string, area *staging.Area) (map[string]ExcelCell, error) {
	return book.scalarTargets(ctx, name, addresses, area, "SUM destination", false)
}

func (book *Workbook) ScalarValueTargets(ctx context.Context, name string, addresses []string, area *staging.Area) (map[string]ExcelCell, error) {
	return book.scalarTargets(ctx, name, addresses, area, "template field", true)
}

func (book *Workbook) scalarTargets(ctx context.Context, name string, addresses []string, area *staging.Area, label string, mergeAnchor bool) (map[string]ExcelCell, error) {
	targets := make([]ExcelTableBounds, len(addresses))
	rows := make(map[int]map[int]string)
	for i, address := range addresses {
		col, row, err := excelize.CellNameToCoordinates(address)
		if err != nil {
			return nil, err
		}
		targets[i] = ExcelTableBounds{FirstRow: row, LastRow: row, FirstColumn: col, LastColumn: col}
		if rows[row] == nil {
			rows[row] = make(map[int]string)
		}
		rows[row][col] = address
	}
	check := func(reference, kind string, allowAnchor bool) error {
		bounds, err := (ExcelTable{Range: reference}).Bounds()
		if err != nil {
			return err
		}
		for i, target := range targets {
			if overlaps(bounds, target) && (!allowAnchor || target.FirstRow != bounds.FirstRow || target.FirstColumn != bounds.FirstColumn) {
				return fmt.Errorf("the %s %s is inside %s %s", label, addresses[i], kind, reference)
			}
		}
		return nil
	}
	sheet, err := book.worksheet(name)
	if err != nil {
		return nil, err
	}
	tables, err := book.tableDefinitions(sheet)
	if err != nil {
		return nil, err
	}
	for _, table := range tables {
		if err := check(table.Range, "a table at", false); err != nil {
			return nil, err
		}
	}
	cells := make(map[string]ExcelCell, len(addresses))
	err = book.scanRows(ctx, sheet.name, func(record excelRow) error {
		for _, item := range record.Cells {
			if item.Formula != nil && item.Formula.Ref != "" {
				if err := check(item.Formula.Ref, "a formula range at", false); err != nil {
					return err
				}
			}
		}
		row := rows[record.Index]
		if row == nil {
			return nil
		}
		return book.rowCells(ctx, record, area, func(column int, value ExcelCell) {
			if address, ok := row[column]; ok {
				cells[address] = value
			}
		})
	}, func(ref string) error { return check(ref, "a merged region at", mergeAnchor) })
	if err != nil {
		return nil, err
	}
	for _, address := range addresses {
		cell := cells[address]
		if cell.CellMetadata != 0 || cell.ValueMetadata != 0 || cell.FormulaType == "array" || cell.FormulaType == "shared" || cell.FormulaType == "dataTable" {
			return nil, fmt.Errorf("the %s %s is part of a multi-cell formula or contains rich data", label, address)
		}
	}
	return cells, nil
}
