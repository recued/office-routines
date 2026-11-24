package data

import (
	"bytes"
	"context"
	"encoding/csv"
	"errors"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"

	"officerelay/internal/ooxml"
)

type Selection struct {
	Path  string
	Sheet string
	Table string
}

type Format struct {
	Workbook bool
	Date1904 bool
}

// Rows visits the physical rows of a CSV or an XLSX worksheet in order.
// A workbook read returns its saved cell values.
func Rows(ctx context.Context, path, sheet string, visit func(int, []string) error) error {
	return selectedRows(ctx, Selection{Path: path, Sheet: sheet}, nil, func(row int, values []string, _ Format) error {
		return visit(row, values)
	})
}

func selectedRows(ctx context.Context, selection Selection, snapshot *bytes.Reader, visit func(int, []string, Format) error) error {
	switch strings.ToLower(filepath.Ext(selection.Path)) {
	case ".csv":
		if selection.Sheet != "" || selection.Table != "" {
			return fmt.Errorf("CSV input does not have a worksheet or table")
		}
		var content io.Reader = snapshot
		if snapshot == nil {
			file, err := os.Open(selection.Path)
			if err != nil {
				return err
			}
			defer file.Close()
			content = file
		}
		return walk(ctx, csv.NewReader(content).Read, func(row int, values []string) error {
			return visit(row, values, Format{})
		})
	case ".xlsx":
		return workbookRows(ctx, selection, snapshot, visit)
	default:
		return fmt.Errorf("unsupported input file type for %s", selection.Path)
	}
}

func workbookRows(ctx context.Context, selection Selection, snapshot *bytes.Reader, visit func(int, []string, Format) error) error {
	sheet := selection.Sheet
	firstRow, lastRow, firstColumn, lastColumn := 1, 0, 0, 0
	if selection.Table != "" {
		var table ooxml.ExcelTable
		var err error
		if snapshot != nil {
			table, err = ooxml.FindExcelTableIn(snapshot, snapshot.Size(), sheet, selection.Table)
		} else {
			table, err = ooxml.FindExcelTable(selection.Path, sheet, selection.Table)
		}
		if err != nil {
			return err
		}
		sheet = table.Sheet
		cells := strings.Split(table.Range, ":")
		if len(cells) != 2 {
			return fmt.Errorf("invalid range %q for table %s", table.Range, selection.Table)
		}
		firstColumn, firstRow, err = excelize.CellNameToCoordinates(cells[0])
		if err != nil {
			return err
		}
		lastColumn, lastRow, err = excelize.CellNameToCoordinates(cells[1])
		if err != nil {
			return err
		}
		lastRow -= table.Totals
		if lastRow < firstRow || lastColumn < firstColumn {
			return fmt.Errorf("invalid bounds for table %s", selection.Table)
		}
	}
	if sheet == "" {
		return fmt.Errorf("a worksheet or table name is required for %s", selection.Path)
	}
	var book *excelize.File
	var err error
	options := excelize.Options{RawCellValue: true}
	if snapshot != nil {
		book, err = excelize.OpenReader(snapshot, options)
	} else {
		book, err = excelize.OpenFile(selection.Path, options)
	}
	if book != nil {
		defer book.Close()
	}
	if err != nil {
		return err
	}
	properties, err := book.GetWorkbookProps()
	if err != nil {
		return err
	}
	format := Format{Workbook: true, Date1904: properties.Date1904 != nil && *properties.Date1904}
	rows, err := book.Rows(sheet)
	if err != nil {
		return err
	}
	defer rows.Close()
	number := 0
	return walk(ctx, func() ([]string, error) {
		if lastRow > 0 && number >= lastRow {
			return nil, io.EOF
		}
		if rows.Next() {
			number++
			return rows.Columns()
		}
		if err := rows.Error(); err != nil {
			return nil, err
		}
		return nil, io.EOF
	}, func(row int, values []string) error {
		if row < firstRow {
			return nil
		}
		if firstColumn > 0 {
			from := min(firstColumn-1, len(values))
			to := min(lastColumn, len(values))
			values = values[from:to]
		}
		return visit(row-firstRow+1, values, format)
	})
}

func walk(ctx context.Context, next func() ([]string, error), visit func(int, []string) error) error {
	for number := 1; ; number++ {
		if err := ctx.Err(); err != nil {
			return err
		}
		row, err := next()
		if errors.Is(err, io.EOF) {
			return nil
		}
		if err != nil {
			return fmt.Errorf("row %d: %w", number, err)
		}
		if err := visit(number, row); err != nil {
			return fmt.Errorf("row %d: %w", number, err)
		}
	}
}

func projectSelection(ctx context.Context, selection Selection, snapshot *bytes.Reader, columns []string, visit func(int, []string, Format) error) error {
	return ProjectRows(selection.Path, columns, func(accept func(int, []string, Format) error) error {
		return selectedRows(ctx, selection, snapshot, accept)
	}, visit)
}

// ProjectRows applies the saved-file header and blank-row rules to any
// ordered snapshot that starts with a header row.
func ProjectRows(label string, columns []string, read func(func(int, []string, Format) error) error, visit func(int, []string, Format) error) error {
	for _, column := range columns {
		if column == "" {
			return fmt.Errorf("%s: each projected column needs a header", label)
		}
	}
	var indexes []int
	err := read(func(number int, row []string, format Format) error {
		if number == 1 {
			if len(row) > 0 {
				row[0] = strings.TrimPrefix(row[0], "\ufeff")
			}
			for _, name := range columns {
				index, err := findColumn(row, name)
				if err != nil {
					return err
				}
				indexes = append(indexes, index)
			}
			return nil
		}
		if blank(row) {
			return nil
		}
		values := make([]string, len(indexes))
		for i, index := range indexes {
			if index < len(row) {
				values[i] = row[index]
			}
		}
		return visit(number, values, format)
	})
	if err != nil {
		return fmt.Errorf("%s: %w", label, err)
	}
	if indexes == nil {
		return fmt.Errorf("%s: missing header row", label)
	}
	return nil
}

func findColumn(header []string, name string) (int, error) {
	found := -1
	for i, value := range header {
		if value == name {
			if found >= 0 {
				return 0, fmt.Errorf("column %q appears more than once", name)
			}
			found = i
		}
	}
	if found < 0 {
		return 0, fmt.Errorf("column %q is missing", name)
	}
	return found, nil
}

func blank(row []string) bool {
	for _, value := range row {
		if value != "" {
			return false
		}
	}
	return true
}

func NonnegativeInteger(value, column string) (int64, error) {
	number, err := strconv.ParseInt(strings.TrimSpace(value), 10, 64)
	if err != nil || number < 0 {
		return 0, fmt.Errorf("%q must contain a nonnegative integer", column)
	}
	return number, nil
}
