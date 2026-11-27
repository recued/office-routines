package data

import (
	"bytes"
	"context"
	"crypto/sha256"
	"encoding/binary"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"strings"

	"officeroutines/internal/filescope"
	"officeroutines/internal/ooxml"
	"officeroutines/internal/staging"
)

type ReadStats struct {
	SourceReads    int `json:"source_reads"`
	WorksheetReads int `json:"worksheet_reads,omitempty"`
	SavedSnapshots int `json:"saved_snapshots"`
	CacheHits      int `json:"cache_hits"`
	LiveSnapshots  int `json:"live_snapshots,omitempty"`
	LiveTables     int `json:"live_tables,omitempty"`
	OfficeSyncs    int `json:"office_syncs,omitempty"`
}

// Reader belongs to a single job. Its cache may be shared by other jobs.
type Reader struct {
	Cache   *Cache
	Fresh   bool
	Excel   LiveExcel
	Scratch *staging.Area
	Stats   ReadStats
}

type Projection struct {
	Selection Selection
	Columns   []string
	Visit     func(int, []string, Format) error
}

type projectedFile struct {
	path  string
	views []Projection
}

// Project resolves headers and visits the requested columns in physical row order.
func (reader *Reader) Project(ctx context.Context, path, sheet string, columns []string, visit func(int, []string) error) error {
	return reader.ProjectSelection(ctx, Selection{Path: path, Sheet: sheet}, columns, func(row int, values []string, _ Format) error {
		return visit(row, values)
	})
}

func (reader *Reader) ProjectSelection(ctx context.Context, selection Selection, columns []string, visit func(int, []string, Format) error) error {
	return reader.ProjectAll(ctx, []Projection{{Selection: selection, Columns: columns, Visit: visit}})
}

// ProjectAll opens each saved file once. Different projections of a sheet
// receive rows from the same traversal, including overlapping named tables.
func (reader *Reader) ProjectAll(ctx context.Context, projections []Projection) error {
	var files []projectedFile
	byPath := make(map[string]int)
	for _, projection := range projections {
		if err := validHeaders(projection.Columns); err != nil {
			return fmt.Errorf("%s: %w", projection.Selection.Path, err)
		}
		path, err := filescope.Source(ctx, projection.Selection.Path)
		if err != nil {
			return err
		}
		path, err = CanonicalPath(path)
		if err != nil {
			return err
		}
		index, found := byPath[path]
		if !found {
			index = len(files)
			byPath[path] = index
			files = append(files, projectedFile{path: path})
		}
		projection.Selection.Path = path
		files[index].views = append(files[index].views, projection)
	}
	for _, file := range files {
		if err := ctx.Err(); err != nil {
			return err
		}
		if err := reader.projectFile(ctx, file); err != nil {
			return fmt.Errorf("%s: %w", file.path, err)
		}
	}
	return nil
}

func CanonicalPath(path string) (string, error) {
	absolute, err := filepath.Abs(path)
	if err != nil {
		return "", err
	}
	return filepath.EvalSymlinks(absolute)
}

func openSource(path string) (*os.File, os.FileInfo, error) {
	info, err := os.Stat(path)
	if err != nil {
		return nil, nil, err
	}
	if !info.Mode().IsRegular() {
		return nil, nil, fmt.Errorf("%s is not a regular input file", path)
	}
	file, err := os.Open(path)
	if err != nil {
		return nil, nil, err
	}
	opened, err := file.Stat()
	if err != nil {
		file.Close()
		return nil, nil, err
	}
	if !sameVersion(info, opened) {
		file.Close()
		return nil, nil, fmt.Errorf("%s changed while opening the input", path)
	}
	return file, opened, nil
}

func sameVersion(a, b os.FileInfo) bool {
	return os.SameFile(a, b) && a.Size() == b.Size() && a.ModTime().Equal(b.ModTime())
}

type fileRead struct {
	projection Projection
	projector  rowProjector
	key        cacheKey
	rows       projectedRows
	cacheLimit int
}

func (read *fileRead) accept(number int, row []string, format Format) error {
	if read.cacheLimit > 0 && !read.rows.append(number, row, format, read.cacheLimit) {
		read.rows.payload = nil
		read.cacheLimit = 0
	}
	return read.projection.Visit(number, row, format)
}

func (reader *Reader) projectFile(ctx context.Context, source projectedFile) error {
	file, info, err := openSource(source.path)
	if err != nil {
		return err
	}
	defer file.Close()
	var input io.ReaderAt = file
	limit := reader.Cache.entryLimit()
	cacheable := limit > 0 && info.Size() <= int64(limit)
	var digest [sha256.Size]byte
	if cacheable {
		content := make([]byte, int(info.Size()))
		if _, err := io.ReadFull(file, content); err != nil {
			return fmt.Errorf("capture saved input: %w", err)
		}
		input = bytes.NewReader(content)
		digest = sha256.Sum256(content)
		reader.Stats.SavedSnapshots++
	}
	reads := make([]*fileRead, 0, len(source.views))
	for _, projection := range source.views {
		read := &fileRead{projection: projection}
		read.projector = rowProjector{columns: projection.Columns, visit: read.accept}
		if cacheable {
			key, err := projectionKey(projection.Selection, projection.Columns, digest)
			if err != nil {
				return err
			}
			read.key = key
			if rows, hit := reader.Cache.get(key); hit && !reader.Fresh {
				reader.Stats.CacheHits++
				if err := rows.replay(ctx, source.path, len(projection.Columns), projection.Visit); err != nil {
					return err
				}
				continue
			}
		}
		reads = append(reads, read)
	}
	if len(reads) > 0 {
		if cacheable {
			for _, read := range reads {
				// Several new projections share one file's cache assembly budget.
				read.cacheLimit = limit / len(reads)
			}
		}
		reader.Stats.SourceReads++
		if err := reader.scan(ctx, source.path, input, info.Size(), reads); err != nil {
			return err
		}
		for _, read := range reads {
			if err := read.projector.finish(); err != nil {
				return err
			}
		}
	}
	after, err := os.Stat(source.path)
	if err != nil {
		return err
	}
	if !sameVersion(info, after) {
		return fmt.Errorf("input changed while reading it")
	}
	for _, read := range reads {
		if read.cacheLimit > 0 {
			read.rows.payload = bytes.Clone(read.rows.payload)
			reader.Cache.add(read.key, read.rows)
		}
	}
	return nil
}

func (reader *Reader) scan(ctx context.Context, path string, input io.ReaderAt, size int64, reads []*fileRead) error {
	switch strings.ToLower(filepath.Ext(path)) {
	case ".csv":
		for _, read := range reads {
			selection := read.projection.Selection
			if selection.Sheet != "" || selection.Table != "" {
				return fmt.Errorf("CSV input does not have a worksheet or table")
			}
		}
		return csvRows(ctx, io.NewSectionReader(input, 0, size), func(number int, row []string) error {
			for _, read := range reads {
				if err := read.projector.accept(number, row, Format{}); err != nil {
					return err
				}
			}
			return nil
		})
	case ".xlsx":
		return reader.scanWorkbook(ctx, input, size, reads)
	default:
		return fmt.Errorf("unsupported input file type")
	}
}

type sheetRead struct {
	window ooxml.ExcelTableBounds
	read   *fileRead
	table  string
}

func (reader *Reader) scanWorkbook(ctx context.Context, input io.ReaderAt, size int64, reads []*fileRead) (err error) {
	book, err := ooxml.OpenWorkbook(input, size)
	if err != nil {
		return err
	}
	defer func() { err = errors.Join(err, book.Close()) }()
	var order []string
	sheets := make(map[string][]sheetRead)
	for _, read := range reads {
		selection := read.projection.Selection
		window := ooxml.ExcelTableBounds{FirstRow: 1}
		var sheet, tableName string
		if selection.Table != "" {
			table, err := book.Table(selection.Sheet, selection.Table)
			if err != nil {
				return err
			}
			window, err = table.Bounds()
			if err != nil {
				return err
			}
			sheet, tableName = table.Sheet, table.Name
		} else {
			sheet, err = book.Sheet(selection.Sheet)
			if err != nil {
				return err
			}
		}
		if _, found := sheets[sheet]; !found {
			order = append(order, sheet)
		}
		sheets[sheet] = append(sheets[sheet], sheetRead{window: window, read: read, table: tableName})
	}
	for _, sheet := range order {
		reader.Stats.WorksheetReads++
		if err := book.Rows(ctx, sheet, reader.Scratch, func(number int, row []string) error {
			for _, selected := range sheets[sheet] {
				window := selected.window
				if number < window.FirstRow || window.LastRow > 0 && number > window.LastRow {
					continue
				}
				fields := row
				if window.FirstColumn > 0 {
					fields = row[min(window.FirstColumn-1, len(row)):min(window.LastColumn, len(row))]
				}
				format := Format{Workbook: true, Date1904: book.Date1904,
					Sheet: sheet, Table: selected.table, RowOffset: window.FirstRow - 1}
				if err := selected.read.projector.accept(number-window.FirstRow+1, fields, format); err != nil {
					return err
				}
			}
			return nil
		}); err != nil {
			return fmt.Errorf("worksheet %q: %w", sheet, err)
		}
	}
	return nil
}

func projectionKey(selection Selection, columns []string, digest [sha256.Size]byte) (cacheKey, error) {
	descriptor, err := json.Marshal(struct {
		Selection Selection
		Columns   []string
		Content   [sha256.Size]byte
	}{selection, columns, digest})
	if err != nil {
		return cacheKey{}, err
	}
	return sha256.Sum256(descriptor), nil
}

type projectedRows struct {
	format  Format
	payload []byte
}

func (rows *projectedRows) append(number int, fields []string, format Format, limit int) bool {
	needed := (len(fields) + 1) * binary.MaxVarintLen64
	for _, field := range fields {
		needed += len(field)
	}
	if needed > limit-len(rows.payload) {
		return false
	}
	rows.format = format
	rows.payload = binary.AppendUvarint(rows.payload, uint64(number))
	for _, field := range fields {
		rows.payload = binary.AppendUvarint(rows.payload, uint64(len(field)))
		rows.payload = append(rows.payload, field...)
	}
	return true
}

func (rows projectedRows) replay(ctx context.Context, path string, width int, visit func(int, []string, Format) error) error {
	payload := rows.payload
	for len(payload) > 0 {
		if err := ctx.Err(); err != nil {
			return err
		}
		number, size := binary.Uvarint(payload)
		payload = payload[size:]
		fields := make([]string, width)
		for i := range fields {
			length, size := binary.Uvarint(payload)
			payload = payload[size:]
			fields[i] = string(payload[:length])
			payload = payload[length:]
		}
		if err := visit(int(number), fields, rows.format); err != nil {
			return fmt.Errorf("%s: row %d: %w", path, number, err)
		}
	}
	return ctx.Err()
}
