package recipes

import (
	"fmt"

	"officeroutines/internal/data"
)

const (
	WriteTotalName  = "write-total"
	SelectExcelName = "select-excel"
)

// Total describes the same SUM operation that the Excel pane can record.
type Total struct {
	Source      *data.ExcelSelection `json:"source,omitempty" jsonschema:"Excel range, table column, or keyed row to sum"`
	Table       string               `json:"table,omitempty" jsonschema:"Named Excel table for the table and columns input form"`
	Columns     []string             `json:"columns,omitempty" jsonschema:"One column for a table total, or the headers to sum in the row selected by row"`
	Row         *data.ExcelRowKey    `json:"row,omitempty" jsonschema:"Typed key for the table and columns input form. Supply exactly one of value, number, or boolean"`
	Destination data.ExcelCellRef    `json:"destination" jsonschema:"Workbook-scoped name or a worksheet and one A1 cell"`
}

func (total Total) Recipe() (Recipe, error) {
	source := data.ExcelSelection{Table: total.Table}
	switch {
	case total.Source != nil:
		if total.Table != "" || total.Columns != nil || total.Row != nil {
			return Recipe{}, fmt.Errorf("choose either source or table, columns, and an optional row")
		}
		source = *total.Source
	case total.Row != nil:
		source.Row = &data.ExcelRowSelection{ExcelRowKey: *total.Row, Columns: total.Columns}
	default:
		if len(total.Columns) != 1 {
			return Recipe{}, fmt.Errorf("choose one column for a table total or specify a row key to total several columns")
		}
		source.Column = total.Columns[0]
	}
	sum := data.ExcelSum{Destination: total.Destination}
	if source.Row != nil {
		row, err := source.RowSource()
		if err != nil {
			return Recipe{}, err
		}
		sum.RowSource = row
	} else {
		sum.Source = source
	}
	if err := sum.Validate(); err != nil {
		return Recipe{}, err
	}
	return Recipe{Version: Version, Sum: &sum}, nil
}
