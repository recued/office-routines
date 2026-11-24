package pipeline

import (
	"bytes"
	"context"
	"crypto/sha256"
	"encoding/csv"
	"encoding/json"
	"errors"
	"fmt"
	"hash"
	"os"
	"path/filepath"
	"slices"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"

	"officerelay/internal/data"
)

type splitFile struct {
	Key  []*string `json:"key"`
	File string    `json:"file"`
	Rows int       `json:"rows"`
}

func (run *engine) export(ctx context.Context, stage string, output Output) (int, int, error) {
	table, err := run.table(output.Table)
	if err != nil {
		return 0, 0, err
	}
	if len(output.SplitBy) == 0 {
		if output.Folder != "" || output.Format != "" || !baseName(output.File) {
			return 0, 0, fmt.Errorf("output must name a CSV or XLSX file")
		}
		file, err := newWriter(filepath.Join(stage, output.File), table.columns)
		if err != nil {
			return 0, 0, err
		}
		defer file.close()
		err = run.readRows(ctx, table, "_ord", file.write)
		if err != nil {
			return 0, 0, err
		}
		if err := file.finish(ctx); err != nil {
			return 0, 0, err
		}
		return 1, file.rows - 1, nil
	}
	if output.File != "" || !baseName(output.Folder) ||
		(output.Format != "csv" && output.Format != "xlsx") {
		return 0, 0, fmt.Errorf("split output needs a new folder and the format csv or xlsx")
	}
	return run.split(ctx, table, filepath.Join(stage, output.Folder), output)
}

func (run *engine) split(ctx context.Context, table relation, folder string, output Output) (int, int, error) {
	keys, err := table.keys(output.SplitBy, "")
	if err != nil {
		return 0, 0, err
	}
	indexes := make([]int, 0, len(keys))
	for _, key := range output.SplitBy {
		index, _ := table.column(key)
		indexes = append(indexes, index)
	}
	if err := os.Mkdir(folder, 0o700); err != nil {
		return 0, 0, err
	}
	files := make([]splitFile, 0)
	var current *outputWriter
	var previous []byte
	var entry splitFile
	rows := 0
	finish := func() error {
		if current == nil {
			return nil
		}
		if err := current.finish(ctx); err != nil {
			return err
		}
		entry.Rows = current.rows - 1
		rows += entry.Rows
		files = append(files, entry)
		current = nil
		return nil
	}
	defer func() {
		if current != nil {
			current.close()
		}
	}()
	err = run.readRows(ctx, table, strings.Join(keys, ",")+", _ord", func(values []any) error {
		key := make([]*string, len(indexes))
		for i, index := range indexes {
			if values[index] != nil {
				text := table.columns[index].text(values[index])
				key[i] = &text
			}
		}
		encoded, err := json.Marshal(key)
		if err != nil {
			return err
		}
		if !bytes.Equal(previous, encoded) {
			if err := finish(); err != nil {
				return err
			}
			digest := sha256.Sum256(encoded)
			entry = splitFile{Key: key, File: fmt.Sprintf("group-%x.%s", digest[:16], output.Format)}
			current, err = newWriter(filepath.Join(folder, entry.File), table.columns)
			if err != nil {
				return err
			}
			previous = encoded
		}
		return current.write(values)
	})
	if err != nil {
		return 0, 0, err
	}
	if err := finish(); err != nil {
		return 0, 0, err
	}
	payload, err := json.MarshalIndent(struct {
		Keys  []string    `json:"keys"`
		Files []splitFile `json:"files"`
	}{output.SplitBy, files}, "", "  ")
	if err != nil {
		return 0, 0, err
	}
	if err := os.WriteFile(filepath.Join(folder, "groups.json"), append(payload, '\n'), 0o600); err != nil {
		return 0, 0, err
	}
	return len(files) + 1, rows, nil
}

func baseName(name string) bool {
	if !filepath.IsLocal(name) || filepath.Base(name) != name ||
		strings.ContainsAny(name, "\\/:*?\"<>|") ||
		strings.TrimRight(name, ". ") != name {
		return false
	}
	for _, r := range name {
		if r < 32 {
			return false
		}
	}
	return true
}

func (run *engine) readRows(ctx context.Context, table relation, order string, visit func([]any) error) error {
	query := "SELECT " + strings.Join(table.refs(""), ",") + " FROM " + table.id + " ORDER BY " + order
	rows, err := run.store.conn.QueryContext(ctx, query)
	if err != nil {
		return err
	}
	defer rows.Close()
	values := make([]any, len(table.columns))
	fields := make([]any, len(values))
	for i := range values {
		fields[i] = &values[i]
	}
	for rows.Next() {
		if err := rows.Scan(fields...); err != nil {
			return err
		}
		if err := visit(values); err != nil {
			return err
		}
	}
	return rows.Err()
}

type outputWriter struct {
	path          string
	columns       []Column
	rows          int
	want          hash.Hash
	file          *os.File
	csv           *csv.Writer
	book          *excelize.File
	stream        *excelize.StreamWriter
	decimalStyles map[int]int
}

func newWriter(path string, columns []Column) (*outputWriter, error) {
	writer := &outputWriter{path: path, columns: columns, want: sha256.New()}
	if _, err := os.Lstat(path); !errors.Is(err, os.ErrNotExist) {
		if err == nil {
			return nil, fmt.Errorf("output %s is already defined", filepath.Base(path))
		}
		return nil, err
	}
	switch strings.ToLower(filepath.Ext(path)) {
	case ".csv":
		file, err := os.OpenFile(path, os.O_WRONLY|os.O_CREATE|os.O_EXCL, 0o600)
		if err != nil {
			return nil, err
		}
		writer.file = file
		writer.csv = csv.NewWriter(file)
	case ".xlsx":
		writer.book = excelize.NewFile(excelize.Options{TmpDir: filepath.Dir(path)})
		stream, err := writer.book.NewStreamWriter("Sheet1")
		if err != nil {
			writer.close()
			return nil, err
		}
		writer.stream = stream
		writer.decimalStyles = make(map[int]int)
		for _, column := range columns {
			if column.Type != "decimal" {
				continue
			}
			if _, exists := writer.decimalStyles[column.Scale]; exists {
				continue
			}
			format := "0"
			if column.Scale > 0 {
				format += "." + strings.Repeat("0", column.Scale)
			}
			style, err := writer.book.NewStyle(&excelize.Style{CustomNumFmt: &format})
			if err != nil {
				writer.close()
				return nil, err
			}
			writer.decimalStyles[column.Scale] = style
		}
	default:
		return nil, fmt.Errorf("output %q must end in .csv or .xlsx", path)
	}
	names := make([]string, len(columns))
	for i, column := range columns {
		names[i] = column.Name
	}
	if err := writer.record(names, nil); err != nil {
		writer.close()
		return nil, err
	}
	return writer, nil
}

func (writer *outputWriter) write(values []any) error {
	text := make([]string, len(values))
	cells := make([]any, len(values))
	for i, value := range values {
		column := writer.columns[i]
		text[i] = column.text(value)
		cells[i] = text[i]
		if value == nil {
			cells[i] = nil
		} else if column.Type == "integer" || column.Type == "decimal" {
			number := value.(int64)
			if number >= -999_999_999_999_999 && number <= 999_999_999_999_999 {
				if column.Type == "decimal" && writer.stream != nil {
					decimal, err := strconv.ParseFloat(text[i], 64)
					if err != nil {
						return err
					}
					cells[i] = excelize.Cell{StyleID: writer.decimalStyles[column.Scale], Value: decimal}
				} else {
					cells[i] = number
				}
			}
		} else if column.Type == "boolean" {
			cells[i] = value.(int64) != 0
		}
	}
	return writer.record(text, cells)
}

func (writer *outputWriter) record(text []string, cells []any) error {
	writer.rows++
	if err := json.NewEncoder(writer.want).Encode(text); err != nil {
		return err
	}
	if writer.csv != nil {
		if len(text) == 1 && text[0] == "" {
			// A quoted empty field is a row. A bare empty line is skipped by CSV readers.
			writer.csv.Flush()
			if err := writer.csv.Error(); err != nil {
				return err
			}
			_, err := writer.file.WriteString("\"\"\n")
			return err
		}
		return writer.csv.Write(text)
	}
	address, err := excelize.CoordinatesToCellName(1, writer.rows)
	if err != nil {
		return err
	}
	if cells == nil {
		cells = make([]any, len(text))
		for i, value := range text {
			cells[i] = value
		}
	}
	return writer.stream.SetRow(address, cells)
}

func (writer *outputWriter) finish(ctx context.Context) error {
	if writer.csv != nil {
		writer.csv.Flush()
		if err := writer.csv.Error(); err != nil {
			return err
		}
	} else {
		if writer.rows > 1 {
			last, err := excelize.CoordinatesToCellName(len(writer.columns), writer.rows)
			if err != nil {
				return err
			}
			if err := writer.stream.AddTable(&excelize.Table{Name: "Result", Range: "A1:" + last}); err != nil {
				return err
			}
		}
		if err := writer.stream.Flush(); err != nil {
			return err
		}
		if err := writer.book.SaveAs(writer.path); err != nil {
			return err
		}
	}
	if err := writer.close(); err != nil {
		return err
	}
	return writer.verify(ctx)
}

func (writer *outputWriter) verify(ctx context.Context) error {
	sheet := ""
	if writer.stream != nil {
		sheet = "Sheet1"
	}
	actual := sha256.New()
	count := 0
	err := data.Rows(ctx, writer.path, sheet, func(row int, fields []string) error {
		if len(fields) > len(writer.columns) || row > writer.rows {
			return fmt.Errorf("unexpected result dimensions")
		}
		for len(fields) < len(writer.columns) {
			fields = append(fields, "")
		}
		if sheet != "" && row > 1 {
			for i, value := range fields {
				column := writer.columns[i]
				if (column.Type == "boolean" || column.Type == "decimal") && value != "" {
					parsed, err := column.parse(value, data.Format{Workbook: true})
					if err != nil {
						return err
					}
					fields[i] = column.text(parsed)
				}
			}
		}
		count++
		return json.NewEncoder(actual).Encode(fields)
	})
	if err != nil {
		return err
	}
	if count != writer.rows || !slices.Equal(writer.want.Sum(nil), actual.Sum(nil)) {
		return fmt.Errorf("saved %s differs from its prepared rows", filepath.Base(writer.path))
	}
	return nil
}

func (writer *outputWriter) close() error {
	if writer.file != nil {
		err := writer.file.Close()
		writer.file = nil
		return err
	}
	if writer.book != nil {
		err := writer.book.Close()
		writer.book = nil
		return err
	}
	return nil
}
