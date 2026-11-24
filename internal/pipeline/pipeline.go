// Package pipeline executes declarative table operations over saved and live inputs.
package pipeline

import (
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"slices"
	"strings"

	"officerelay/internal/data"
)

type relation struct {
	id      string
	columns []Column
}

type engine struct {
	store     *workspace
	reader    *data.Reader
	named     map[string]relation
	loaded    map[string]relation
	snapshots map[liveSelection]tableSnapshot
	nextID    int
}

// Run writes and checks the configured outputs in a private staging directory.
func Run(ctx context.Context, reader *data.Reader, spec Spec, inputs, stage string) (result Result, err error) {
	if len(spec.Sources) == 0 || len(spec.Outputs) == 0 {
		return result, fmt.Errorf("a pipeline needs sources and outputs")
	}
	target, targetVersion, err := checkLiveOutput(ctx, reader.Excel, spec)
	if err != nil {
		return result, err
	}
	scratch, err := os.MkdirTemp(stage, ".officerelay-data-")
	if err != nil {
		return result, err
	}
	defer func() {
		err = errors.Join(err, os.RemoveAll(scratch))
	}()
	path := filepath.Join(scratch, "tables.sqlite")
	storage := spec.Storage
	if storage.DiskBytes == 0 {
		storage.DiskBytes = defaultWorkspaceDisk
	}
	snapshots, snapshotBytes, err := captureLive(ctx, reader, spec.Sources, scratch, storage.DiskBytes-2*pageSize)
	if err != nil {
		return result, err
	}
	storage.DiskBytes -= snapshotBytes
	store, err := openWorkspace(ctx, path, storage)
	if err != nil {
		return result, err
	}
	defer func() {
		err = errors.Join(err, store.close())
	}()
	run := engine{
		store: store, reader: reader, named: make(map[string]relation), loaded: make(map[string]relation), snapshots: snapshots,
	}
	for _, source := range spec.Sources {
		if err := run.load(ctx, inputs, source); err != nil {
			return result, fmt.Errorf("source %q: %w", source.Name, err)
		}
	}
	for _, step := range spec.Steps {
		if err := run.step(ctx, step); err != nil {
			return result, err
		}
	}
	for _, output := range spec.Outputs {
		if target != nil {
			write, err := run.patchLive(ctx, output.Table, *target, targetVersion)
			if err != nil {
				return result, err
			}
			result.Live, result.Rows = &write, write.Rows
			break
		}
		files, rows, err := run.export(ctx, stage, output)
		if err != nil {
			return result, fmt.Errorf("output from %q: %w", output.Table, err)
		}
		result.Files += files
		result.Rows += rows
	}
	result.SourceReads = reader.Stats.SourceReads
	result.Storage = store.mode()
	result.SnapshotBytes = snapshotBytes
	if store.disk {
		info, err := os.Stat(path)
		if err != nil {
			return result, err
		}
		result.DiskBytes = info.Size()
	}
	return result, nil
}

func (run *engine) load(ctx context.Context, root string, source Source) error {
	if err := run.available(source.Name); err != nil {
		return err
	}
	if err := checkColumns(source.Columns); err != nil {
		return err
	}
	if len(source.Files) == 0 {
		return fmt.Errorf("no files were configured")
	}
	var parts []relation
	for _, input := range source.Files {
		headers, err := headerMap(source.Columns, input.Columns)
		if err != nil {
			return err
		}
		if input.Workbook != "" {
			part, err := run.loadLive(ctx, input, source.Columns, headers)
			if err != nil {
				return err
			}
			parts = append(parts, part)
			continue
		}
		paths, err := inputPaths(root, input)
		if err != nil {
			return err
		}
		for _, path := range paths {
			selection := data.Selection{Path: path, Sheet: input.Sheet, Table: input.Table}
			part, err := run.loadFile(ctx, selection, source.Columns, headers)
			if err != nil {
				return err
			}
			parts = append(parts, part)
		}
	}
	if len(parts) == 1 {
		run.named[source.Name] = parts[0]
		return nil
	}
	table, err := run.appendTables(ctx, parts)
	if err != nil {
		return err
	}
	run.named[source.Name] = table
	return nil
}

func inputPaths(root string, input Input) ([]string, error) {
	if strings.TrimSpace(input.Path) == "" {
		return nil, fmt.Errorf("a source path is required")
	}
	path := input.Path
	if !filepath.IsAbs(path) {
		path = filepath.Join(root, path)
	}
	if input.Glob == "" {
		return []string{path}, nil
	}
	if filepath.Base(input.Glob) != input.Glob {
		return nil, fmt.Errorf("a folder glob must select filenames within the folder")
	}
	if _, err := filepath.Match(input.Glob, ""); err != nil {
		return nil, err
	}
	entries, err := os.ReadDir(path)
	if err != nil {
		return nil, err
	}
	var found []string
	for _, entry := range entries {
		matches, _ := filepath.Match(input.Glob, entry.Name())
		if matches && !entry.IsDir() {
			found = append(found, filepath.Join(path, entry.Name()))
		}
	}
	if len(found) == 0 {
		return nil, fmt.Errorf("%s has no files matching %q", path, input.Glob)
	}
	return found, nil
}

func headerMap(columns []Column, mappings map[string]string) ([]string, error) {
	headers := make([]string, len(columns))
	matched := 0
	for i, column := range columns {
		headers[i] = column.Name
		if header, ok := mappings[column.Name]; ok {
			if header == "" {
				return nil, fmt.Errorf("empty input header for column %q", column.Name)
			}
			headers[i] = header
			matched++
		}
	}
	if matched != len(mappings) {
		return nil, fmt.Errorf("source maps an undeclared column")
	}
	return headers, nil
}

func (run *engine) loadFile(ctx context.Context, selection data.Selection, columns []Column, headers []string) (relation, error) {
	var err error
	selection.Path, err = filepath.Abs(selection.Path)
	if err != nil {
		return relation{}, err
	}
	selection.Path, err = filepath.EvalSymlinks(selection.Path)
	if err != nil {
		return relation{}, err
	}
	key, err := json.Marshal(struct {
		Selection data.Selection
		Columns   []Column
		Headers   []string
	}{selection, columns, headers})
	if err != nil {
		return relation{}, err
	}
	return run.loadProjection(ctx, string(key), columns, func(visit func(int, []string, data.Format) error) error {
		return run.reader.ProjectSelection(ctx, selection, headers, visit)
	})
}

func (run *engine) loadProjection(ctx context.Context, key string, columns []Column, read func(func(int, []string, data.Format) error) error) (relation, error) {
	if table, ok := run.loaded[key]; ok {
		return table, nil
	}
	table, err := run.newTable(ctx, columns)
	if err != nil {
		return relation{}, err
	}
	insert := table.insert() + " VALUES (" + placeholders(len(columns)) + ")"
	err = read(func(_ int, row []string, format data.Format) error {
		values := make([]any, len(columns))
		for i, col := range columns {
			value, err := col.parse(row[i], format)
			if err != nil {
				return err
			}
			values[i] = value
		}
		return run.store.exec(ctx, insert, values...)
	})
	if err != nil {
		return relation{}, err
	}
	run.loaded[key] = table
	return table, nil
}

func (run *engine) appendTables(ctx context.Context, inputs []relation) (relation, error) {
	columns := inputs[0].columns
	for _, input := range inputs[1:] {
		if !slices.Equal(input.columns, columns) {
			return relation{}, fmt.Errorf("appended tables require the same columns, types, and order")
		}
	}
	result, err := run.newTable(ctx, columns)
	if err != nil {
		return relation{}, err
	}
	for _, input := range inputs {
		query := "SELECT " + strings.Join(input.refs(""), ",") + " FROM " + input.id + " ORDER BY _ord"
		if err := run.store.exec(ctx, result.insert()+" "+query); err != nil {
			return relation{}, err
		}
	}
	return result, nil
}

func (run *engine) newTable(ctx context.Context, columns []Column) (relation, error) {
	run.nextID++
	table := relation{id: fmt.Sprintf("t%d", run.nextID), columns: columns}
	definitions := []string{"_ord INTEGER PRIMARY KEY"}
	for i, column := range columns {
		definitions = append(definitions, columnRef("", i)+" "+column.sqlType())
	}
	return table, run.store.exec(ctx, "CREATE TABLE "+table.id+" ("+
		strings.Join(definitions, ",")+") STRICT")
}

func (run *engine) available(name string) error {
	if strings.TrimSpace(name) == "" {
		return fmt.Errorf("table name is required")
	}
	if _, found := run.named[name]; found {
		return fmt.Errorf("table name %q is already defined", name)
	}
	return nil
}

func (run *engine) table(name string) (relation, error) {
	table, found := run.named[name]
	if !found {
		return relation{}, fmt.Errorf("unknown input table %q", name)
	}
	return table, nil
}

func (table relation) column(name string) (int, error) {
	for i, column := range table.columns {
		if column.Name == name {
			return i, nil
		}
	}
	return 0, fmt.Errorf("column %q is missing", name)
}

func (table relation) keys(names []string, prefix string) ([]string, error) {
	seen := make(map[string]bool)
	var refs []string
	for _, name := range names {
		if seen[name] {
			return nil, fmt.Errorf("key column %q is listed twice", name)
		}
		seen[name] = true
		i, err := table.column(name)
		if err != nil {
			return nil, err
		}
		refs = append(refs, columnRef(prefix, i))
	}
	return refs, nil
}

func columnRef(prefix string, index int) string {
	return fmt.Sprintf("%sc%d", prefix, index)
}

func (table relation) refs(prefix string) []string {
	values := make([]string, len(table.columns))
	for index := range values {
		values[index] = columnRef(prefix, index)
	}
	return values
}

func (table relation) insert() string {
	return "INSERT INTO " + table.id + " (" + strings.Join(table.refs(""), ",") + ")"
}

func placeholders(count int) string {
	return strings.TrimPrefix(strings.Repeat(",?", count), ",")
}
