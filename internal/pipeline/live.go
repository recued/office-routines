package pipeline

import (
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"os"
	"slices"
	"strconv"
	"strings"

	"officerelay/internal/data"
	"officerelay/internal/staging"
)

const maxSnapshotBytes = 64 << 20

type liveSelection struct {
	Workbook string
	Table    string
}

type tableSnapshot struct {
	path string
	name string
}

type snapshotWriter struct {
	file    *staging.File
	encoder *json.Encoder
	width   int
	want    int
	rows    int
}

type quotaWriter struct {
	file      io.Writer
	remaining *int64
}

func (q quotaWriter) Write(payload []byte) (int, error) {
	if int64(len(payload)) > *q.remaining {
		return 0, fmt.Errorf("live snapshot reached its temporary disk quota")
	}
	n, err := q.file.Write(payload)
	*q.remaining -= int64(n)
	return n, err
}

// Capture each live workbook at job start. Multiple projections read the
// same private table data, so transforms never resume from a newer view.
func captureLive(ctx context.Context, reader *data.Reader, sources []Source, scratch *staging.Area, budget int64) (map[liveSelection]tableSnapshot, int64, error) {
	var order []string
	requests := make(map[string][]string)
	for _, source := range sources {
		for _, input := range source.Files {
			if input.Workbook == "" {
				if input.DateSystem != "" {
					return nil, 0, fmt.Errorf("source %q: date_system applies to live workbooks", source.Name)
				}
				continue
			}
			if input.Path != "" || input.Glob != "" || input.Sheet != "" || strings.TrimSpace(input.Table) == "" {
				return nil, 0, fmt.Errorf("source %q: choose a live workbook and named table or a saved file", source.Name)
			}
			switch input.DateSystem {
			case "", "1900", "1904":
			default:
				return nil, 0, fmt.Errorf("source %q: date_system must be 1900 or 1904", source.Name)
			}
			tables, known := requests[input.Workbook]
			if !known {
				order = append(order, input.Workbook)
			}
			if !slices.ContainsFunc(tables, func(name string) bool { return strings.ToLower(name) == strings.ToLower(input.Table) }) {
				requests[input.Workbook] = append(tables, input.Table)
			}
		}
	}
	if len(order) == 0 {
		return nil, 0, nil
	}
	if reader.Excel == nil {
		return nil, 0, fmt.Errorf("live inputs require an Excel companion connection")
	}
	budget = min(budget, maxSnapshotBytes)
	if budget <= 0 {
		return nil, 0, fmt.Errorf("disk quota leaves no room for live snapshots")
	}
	remaining := budget
	snapshots := make(map[liveSelection]tableSnapshot)
	for _, workbook := range order {
		tables := requests[workbook]
		capture, err := spoolWorkbook(ctx, reader.Excel, workbook, tables, scratch, &remaining, snapshots)
		if err != nil {
			return nil, 0, err
		}
		reader.Stats.LiveSnapshots++
		reader.Stats.LiveTables += len(tables)
		reader.Stats.OfficeSyncs += capture.Syncs
	}
	return snapshots, budget - remaining, nil
}

func spoolWorkbook(ctx context.Context, excel data.LiveExcel, workbook string, tables []string, scratch *staging.Area, remaining *int64, snapshots map[liveSelection]tableSnapshot) (capture data.LiveCapture, err error) {
	writers := make(map[string]*snapshotWriter, len(tables))
	defer func() {
		for _, writer := range writers {
			err = errors.Join(err, writer.file.Close())
		}
	}()
	capture, err = excel.Capture(ctx, workbook, tables, func(batch data.LiveBatch) error {
		if !slices.Contains(tables, batch.Table) {
			return fmt.Errorf("snapshot returned unrequested table %q", batch.Table)
		}
		writer := writers[batch.Table]
		if len(batch.Headers) > 0 {
			if writer != nil || batch.TableID == "" || len(batch.Rows) != 0 ||
				len(batch.Headers) > 16384 || batch.RowCount < 0 || batch.RowCount >= 1048576 {
				return fmt.Errorf("invalid snapshot header for table %q", batch.Table)
			}
			file, err := scratch.Create("excel-*.ndjson")
			if err != nil {
				return err
			}
			writer = &snapshotWriter{
				file: file, encoder: json.NewEncoder(quotaWriter{file: file, remaining: remaining}),
				width: len(batch.Headers), want: batch.RowCount,
			}
			writers[batch.Table] = writer
			return writer.encoder.Encode(batch.Headers)
		}
		if writer == nil || len(batch.Rows) == 0 || writer.rows+len(batch.Rows) > writer.want {
			return fmt.Errorf("invalid row batch for snapshot table %q", batch.Table)
		}
		for _, row := range batch.Rows {
			if len(row) != writer.width {
				return fmt.Errorf("snapshot table %q changed width", batch.Table)
			}
			if err := writer.encoder.Encode(row); err != nil {
				return err
			}
			writer.rows++
		}
		return nil
	})
	if err != nil {
		return capture, fmt.Errorf("capture live workbook %q: %w", workbook, err)
	}
	for _, table := range tables {
		writer := writers[table]
		if writer == nil || writer.rows != writer.want {
			return capture, fmt.Errorf("live workbook %q has an incomplete snapshot of %q", workbook, table)
		}
		snapshots[liveSelection{workbook, strings.ToLower(table)}] = tableSnapshot{path: writer.file.Name(), name: table}
	}
	return capture, nil
}

func (run *engine) loadLive(ctx context.Context, input Input, columns []Column, headers []string, provenance Provenance) (relation, error) {
	selection := liveSelection{input.Workbook, strings.ToLower(input.Table)}
	snapshot, ok := run.snapshots[selection]
	if !ok {
		return relation{}, fmt.Errorf("no live snapshot of %q in %q", input.Table, input.Workbook)
	}
	key, err := json.Marshal(struct {
		Live       liveSelection
		DateSystem string
		Columns    []Column
		Headers    []string
		Provenance Provenance `json:",omitzero"`
	}{selection, input.DateSystem, columns, headers, provenance})
	if err != nil {
		return relation{}, err
	}
	format := data.Format{Workbook: input.DateSystem != "", Date1904: input.DateSystem == "1904", Table: snapshot.name}
	origin := rowOrigin{fields: provenance, workbook: input.Workbook}
	return run.loadProjection(ctx, string(key), columns, origin, func(visit func(int, []string, data.Format) error) error {
		label := fmt.Sprintf("workbook %q table %q", input.Workbook, input.Table)
		return data.ProjectRows(label, headers, func(accept func(int, []string, data.Format) error) error {
			return snapshot.read(ctx, format, accept)
		}, visit)
	})
}

func (snapshot tableSnapshot) read(ctx context.Context, format data.Format, visit func(int, []string, data.Format) error) error {
	file, err := os.Open(snapshot.path)
	if err != nil {
		return err
	}
	defer file.Close()
	decoder := json.NewDecoder(file)
	for number := 1; ; number++ {
		if err := ctx.Err(); err != nil {
			return err
		}
		var fields []string
		if err := decoder.Decode(&fields); err != nil {
			if errors.Is(err, io.EOF) {
				return nil
			}
			return err
		}
		if err := visit(number, fields, format); err != nil {
			return fmt.Errorf("table row %d: %w", number, err)
		}
	}
}

func checkLiveOutput(ctx context.Context, excel data.LiveExcel, spec Spec) (*LiveTarget, data.LiveVersion, error) {
	var version data.LiveVersion
	if !spec.HasLiveOutput() {
		return nil, version, nil
	}
	if len(spec.Outputs) != 1 {
		return nil, version, fmt.Errorf("a live write is one output; run saved exports as a separate job")
	}
	output := spec.Outputs[0]
	if output.File != "" || output.Folder != "" || output.Format != "" || len(output.SplitBy) != 0 || spec.Output != "" {
		return nil, version, fmt.Errorf("choose live table output or a saved path")
	}
	target := output.Live
	if target.Workbook == "" || target.Table == "" || len(target.Keys) == 0 {
		return nil, version, fmt.Errorf("a live output requires a workbook, a table, and key columns")
	}
	if excel == nil {
		return nil, version, fmt.Errorf("live output requires an Excel companion connection")
	}
	version, err := excel.Version(ctx, target.Workbook)
	return target, version, err
}

func (run *engine) patchLive(ctx context.Context, name string, target LiveTarget, version data.LiveVersion) (data.LiveWrite, error) {
	var receipt data.LiveWrite
	table, err := run.table(name)
	if err != nil {
		return receipt, err
	}
	payload := data.LivePatch{Workbook: target.Workbook, Table: target.Table, Version: version}
	payload.Headers, err = headerMap(table.columns, target.Columns)
	if err != nil {
		return receipt, err
	}
	seen := make(map[string]bool)
	for _, header := range payload.Headers {
		key := strings.ToLower(header)
		if seen[key] || strings.TrimSpace(key) == "" {
			return receipt, fmt.Errorf("each live output column requires a distinct target header")
		}
		seen[key] = true
	}
	for _, key := range target.Keys {
		index, err := table.column(key)
		if err != nil {
			return receipt, err
		}
		header := payload.Headers[index]
		if slices.Contains(payload.Keys, header) {
			return receipt, fmt.Errorf("key column %q is listed twice", key)
		}
		payload.Keys = append(payload.Keys, header)
	}
	if len(payload.Headers) <= len(payload.Keys) || len(payload.Headers) > data.MaxLivePatchCells {
		return receipt, fmt.Errorf("live output needs at least one value column within the %d-cell patch limit", data.MaxLivePatchCells)
	}
	maxRows := data.MaxLivePatchCells / len(payload.Headers)
	bytes := 0
	if err := run.readRows(ctx, table, "_ord", func(row []any) error {
		if len(payload.Rows) >= maxRows {
			return fmt.Errorf("live output exceeds the %d-cell patch limit", data.MaxLivePatchCells)
		}
		values := make([]any, len(row))
		for i, column := range table.columns {
			value, err := liveCell(column, row[i])
			if err != nil {
				return err
			}
			values[i] = value
		}
		size, err := json.Marshal(values)
		if err != nil {
			return err
		}
		bytes += len(size) + 1
		if bytes >= data.MaxLivePatchBytes {
			return fmt.Errorf("live output exceeds the patch byte limit")
		}
		payload.Rows = append(payload.Rows, values)
		return nil
	}); err != nil {
		return receipt, err
	}
	if len(payload.Rows) == 0 {
		return receipt, fmt.Errorf("live output has no rows to update")
	}
	receipt, err = run.reader.Excel.Patch(ctx, payload)
	if err != nil {
		return receipt, err
	}
	want := len(payload.Rows) * (len(payload.Headers) - len(payload.Keys))
	if receipt.Rows != len(payload.Rows) || receipt.Cells != want || receipt.Version.Binding != version.Binding ||
		receipt.Version.Revision <= version.Revision || receipt.Syncs < 1 {
		return data.LiveWrite{}, fmt.Errorf("live write outcome could not be verified; inspect the table before retrying")
	}
	return receipt, nil
}

func liveCell(column Column, value any) (any, error) {
	if value == nil {
		return nil, nil
	}
	switch column.Type {
	case "integer", "decimal":
		const excelDigits = 999_999_999_999_999
		number := value.(int64)
		if number < -excelDigits || number > excelDigits {
			return column.text(value), nil
		}
		if column.Type == "decimal" {
			return strconv.ParseFloat(column.text(value), 64)
		}
		return number, nil
	case "boolean":
		return value.(int64) != 0, nil
	default:
		return column.text(value), nil
	}
}
