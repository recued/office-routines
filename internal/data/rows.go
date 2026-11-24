package data

import (
	"context"
	"encoding/csv"
	"errors"
	"fmt"
	"io"
	"path/filepath"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"
	"officerelay/internal/ooxml"
	"officerelay/internal/staging"
)

type Selection struct {
	Path  string
	Sheet string
	Table string
}

type Format struct {
	Workbook  bool
	Date1904  bool
	Sheet     string
	Table     string
	RowOffset int
}

// Rows visits worksheet or CSV records in order for independent readback.
func Rows(ctx context.Context, path, sheet string, visit func(int, []string) error) error {
	return rows(ctx, path, sheet, nil, visit)
}

func rows(ctx context.Context, path, sheet string, scratch *staging.Area, visit func(int, []string) error) (err error) {
	file, info, err := openSource(path)
	if err != nil {
		return err
	}
	defer file.Close()
	switch strings.ToLower(filepath.Ext(path)) {
	case ".csv":
		if sheet != "" {
			return fmt.Errorf("CSV input does not have a worksheet")
		}
		return csvRows(ctx, file, visit)
	case ".xlsx":
		var book *ooxml.Workbook
		book, err = ooxml.OpenWorkbook(file, info.Size())
		if err != nil {
			return err
		}
		defer func() { err = errors.Join(err, book.Close()) }()
		return book.Rows(ctx, sheet, scratch, visit)
	default:
		return fmt.Errorf("unsupported input file type for %s", path)
	}
}

func csvRows(ctx context.Context, file io.Reader, visit func(int, []string) error) error {
	source := staging.NewRecordReader(file)
	reader := csv.NewReader(source)
	for number := 1; ; number++ {
		if err := ctx.Err(); err != nil {
			return err
		}
		source.Reset()
		before := reader.InputOffset()
		values, err := reader.Read()
		if errors.Is(err, io.EOF) {
			return nil
		}
		if err == nil && reader.InputOffset()-before > staging.RecordBytes {
			err = fmt.Errorf("CSV record exceeds %d bytes", staging.RecordBytes)
		}
		if err == nil {
			err = visit(number, values)
		}
		if err != nil {
			return fmt.Errorf("row %d: %w", number, err)
		}
	}
}

type rowWindow struct {
	firstRow    int
	lastRow     int
	firstColumn int
	lastColumn  int
}

func tableWindow(table ooxml.ExcelTable) (rowWindow, error) {
	start, end, ok := strings.Cut(table.Range, ":")
	if !ok {
		return rowWindow{}, fmt.Errorf("invalid table range %q", table.Range)
	}
	firstColumn, firstRow, err := excelize.CellNameToCoordinates(start)
	if err != nil {
		return rowWindow{}, err
	}
	lastColumn, lastRow, err := excelize.CellNameToCoordinates(end)
	if err != nil {
		return rowWindow{}, err
	}
	lastRow -= table.Totals
	if lastRow < firstRow || lastColumn < firstColumn {
		return rowWindow{}, fmt.Errorf("invalid bounds for table range %s", table.Range)
	}
	return rowWindow{firstRow, lastRow, firstColumn, lastColumn}, nil
}

type rowProjector struct {
	columns []string
	indexes []int
	visit   func(int, []string, Format) error
}

func (p *rowProjector) accept(number int, row []string, format Format) error {
	if number == 1 {
		for _, name := range p.columns {
			index, err := findColumn(row, name)
			if err != nil {
				return err
			}
			p.indexes = append(p.indexes, index)
		}
		return nil
	}
	if blank(row) {
		return nil
	}
	values := make([]string, len(p.indexes))
	for i, index := range p.indexes {
		if index < len(row) {
			values[i] = row[index]
		}
	}
	return p.visit(number, values, format)
}

func (p *rowProjector) finish() error {
	if p.indexes == nil {
		return fmt.Errorf("missing header row")
	}
	return nil
}

func validHeaders(columns []string) error {
	if len(columns) == 0 {
		return fmt.Errorf("a projection requires columns")
	}
	for _, column := range columns {
		if column == "" {
			return fmt.Errorf("each projected column needs a header")
		}
	}
	return nil
}

// ProjectRows applies the same header and blank-row rules to live snapshots.
func ProjectRows(label string, columns []string, read func(func(int, []string, Format) error) error, visit func(int, []string, Format) error) error {
	if err := validHeaders(columns); err != nil {
		return fmt.Errorf("%s: %w", label, err)
	}
	p := rowProjector{columns: columns, visit: visit}
	if err := read(p.accept); err != nil {
		return fmt.Errorf("%s: %w", label, err)
	}
	if err := p.finish(); err != nil {
		return fmt.Errorf("%s: %w", label, err)
	}
	return nil
}

func findColumn(header []string, name string) (int, error) {
	match := -1
	for i, col := range header {
		if i == 0 {
			col = strings.TrimPrefix(col, "\ufeff")
		}
		if col != name {
			continue
		}
		if match >= 0 {
			return 0, fmt.Errorf("duplicate header %q", name)
		}
		match = i
	}
	if match < 0 {
		return 0, fmt.Errorf("missing header %q", name)
	}
	return match, nil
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
		return 0, fmt.Errorf("column %q expects a nonnegative integer, got %q", column, value)
	}
	return number, nil
}
