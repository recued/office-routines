package data

import (
	"bytes"
	"context"
	"crypto/sha256"
	"encoding/binary"
	"encoding/json"
	"fmt"
	"io"
	"os"
	"path/filepath"
)

type ReadStats struct {
	SourceReads    int `json:"source_reads"`
	SavedSnapshots int `json:"saved_snapshots"`
	CacheHits      int `json:"cache_hits"`
	LiveSnapshots  int `json:"live_snapshots,omitempty"`
	LiveTables     int `json:"live_tables,omitempty"`
	OfficeSyncs    int `json:"office_syncs,omitempty"`
}

// Reader belongs to a single job. Its cache may be shared by other jobs.
type Reader struct {
	Cache *Cache
	Fresh bool
	Excel LiveExcel
	Stats ReadStats
}

// Project resolves headers and visits the requested columns in physical row order.
func (reader *Reader) Project(ctx context.Context, path, sheet string, columns []string, visit func(int, []string) error) error {
	return reader.ProjectSelection(ctx, Selection{Path: path, Sheet: sheet}, columns, func(row int, values []string, _ Format) error {
		return visit(row, values)
	})
}

func (reader *Reader) ProjectSelection(ctx context.Context, selection Selection, columns []string, visit func(int, []string, Format) error) error {
	if err := ctx.Err(); err != nil {
		return err
	}
	limit := reader.Cache.entryLimit()
	content, err := captureSmallFile(selection.Path, limit)
	if err != nil {
		return err
	}
	if content == nil {
		reader.Stats.SourceReads++
		return projectSelection(ctx, selection, nil, columns, visit)
	}
	reader.Stats.SavedSnapshots++
	key, err := projectionKey(selection, columns, content)
	if err != nil {
		return err
	}
	if !reader.Fresh {
		if rows, found := reader.Cache.get(key); found {
			reader.Stats.CacheHits++
			return rows.replay(ctx, selection.Path, len(columns), visit)
		}
	}
	reader.Stats.SourceReads++
	var rows projectedRows
	err = projectSelection(ctx, selection, bytes.NewReader(content), columns, func(number int, fields []string, format Format) error {
		if limit > 0 && !rows.append(number, fields, format, limit) {
			rows.payload = nil
			limit = 0
		}
		return visit(number, fields, format)
	})
	if err == nil && limit > 0 {
		rows.payload = bytes.Clone(rows.payload)
		reader.Cache.add(key, rows)
	}
	return err
}

// Capturing small files allows the digest and the parser to use the same
// bytes. Large sources keep the normal streaming path with no cached copy.
func captureSmallFile(path string, limit int) ([]byte, error) {
	info, err := os.Stat(path)
	if err != nil {
		return nil, err
	}
	if !info.Mode().IsRegular() {
		return nil, fmt.Errorf("%s is not a regular input file", path)
	}
	if limit == 0 || info.Size() > int64(limit) {
		return nil, nil
	}
	file, err := os.Open(path)
	if err != nil {
		return nil, err
	}
	defer file.Close()
	opened, err := file.Stat()
	if err != nil {
		return nil, err
	}
	if !os.SameFile(info, opened) || opened.Size() != info.Size() || opened.ModTime() != info.ModTime() {
		return nil, fmt.Errorf("%s changed while opening the input", path)
	}
	content := make([]byte, int(opened.Size()))
	if _, err := io.ReadFull(file, content); err != nil {
		return nil, fmt.Errorf("capture %s: %w", path, err)
	}
	after, err := file.Stat()
	if err != nil {
		return nil, err
	}
	if after.Size() != opened.Size() || after.ModTime() != opened.ModTime() {
		return nil, fmt.Errorf("%s changed while reading the input", path)
	}
	return content, nil
}

func projectionKey(selection Selection, columns []string, content []byte) (cacheKey, error) {
	path, err := filepath.Abs(selection.Path)
	if err != nil {
		return cacheKey{}, err
	}
	selection.Path = path
	descriptor, err := json.Marshal(struct {
		Selection Selection
		Columns   []string
		Content   [sha256.Size]byte
	}{selection, columns, sha256.Sum256(content)})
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
