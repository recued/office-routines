package data

import (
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
)

// Rows visits the physical rows of a CSV or an XLSX worksheet in order.
// A workbook read returns its saved cell values.
func Rows(ctx context.Context, path, sheet string, visit func(int, []string) error) error {
	switch strings.ToLower(filepath.Ext(path)) {
	case ".csv":
		file, err := os.Open(path)
		if err != nil {
			return err
		}
		defer file.Close()
		return walk(ctx, csv.NewReader(file).Read, visit)
	case ".xlsx":
		if sheet == "" {
			return fmt.Errorf("a worksheet name is required for %s", path)
		}
		book, err := excelize.OpenFile(path, excelize.Options{RawCellValue: true})
		if err != nil {
			return err
		}
		defer book.Close()
		rows, err := book.Rows(sheet)
		if err != nil {
			return err
		}
		defer rows.Close()
		return walk(ctx, func() ([]string, error) {
			if rows.Next() {
				return rows.Columns()
			}
			if err := rows.Error(); err != nil {
				return nil, err
			}
			return nil, io.EOF
		}, visit)
	default:
		return fmt.Errorf("unsupported input file type for %s", path)
	}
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

// Project resolves headers once and visits data rows with the requested columns.
func Project(ctx context.Context, path, sheet string, columns []string, visit func(int, []string) error) error {
	for _, column := range columns {
		if column == "" {
			return fmt.Errorf("%s: each projected column needs a header", path)
		}
	}
	var indexes []int
	err := Rows(ctx, path, sheet, func(number int, row []string) error {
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
		return visit(number, values)
	})
	if err != nil {
		return fmt.Errorf("%s: %w", path, err)
	}
	if indexes == nil {
		return fmt.Errorf("%s: missing header row", path)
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
