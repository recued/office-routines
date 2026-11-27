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

	"officeroutines/internal/data"
	"officeroutines/internal/filescope"
	"officeroutines/internal/officecli"
	"officeroutines/internal/staging"
)

type relation struct {
	id      string
	columns []Column
}

type engine struct {
	store     *workspace
	reader    *data.Reader
	office    officecli.Client
	named     map[string]relation
	loaded    map[string]relation
	snapshots map[liveSelection]tableSnapshot
	nextID    int
}

// Run writes and checks the configured outputs in a private staging directory.
func Run(ctx context.Context, reader *data.Reader, spec Spec, inputs, stage string) (Result, error) {
	return execute(ctx, reader, spec, inputs, stage, nil)
}

func execute(ctx context.Context, reader *data.Reader, spec Spec, inputs, stage string, preview *WorkbookPreview) (result Result, err error) {
	if len(spec.Sources) == 0 || len(spec.Outputs) == 0 {
		return result, fmt.Errorf("a pipeline needs sources and outputs")
	}
	storage, err := spec.Storage.normalized()
	if err != nil {
		return result, err
	}
	target, targetVersion, err := checkLiveOutput(ctx, reader.Excel, spec)
	if err != nil {
		return result, err
	}
	scratch, err := staging.New(stage, storage.DiskBytes)
	if err != nil {
		return result, err
	}
	defer func() {
		err = errors.Join(err, scratch.Close())
	}()
	previous := reader.Scratch
	reader.Scratch = scratch
	defer func() { reader.Scratch = previous }()
	snapshots, snapshotBytes, err := captureLive(ctx, reader, spec.Sources, scratch, storage.DiskBytes-2*pageSize)
	if err != nil {
		return result, err
	}
	store, err := openWorkspace(ctx, scratch, storage)
	if err != nil {
		return result, err
	}
	defer func() {
		err = errors.Join(err, store.close())
	}()
	run := engine{
		store: store, reader: reader, named: make(map[string]relation), loaded: make(map[string]relation), snapshots: snapshots,
	}
	if err := run.loadSources(ctx, inputs, spec.Sources); err != nil {
		return result, err
	}
	for _, snapshot := range snapshots {
		if err := scratch.Remove(filepath.Base(snapshot.path)); err != nil {
			return result, err
		}
	}
	for _, step := range spec.Steps {
		if err := run.step(ctx, step); err != nil {
			return result, err
		}
	}
	for _, output := range spec.Outputs {
		if preview != nil {
			table, err := run.table(output.Table)
			if err != nil {
				return result, err
			}
			result.Rows, err = run.patchWorkbook(ctx, table, inputs, stage, output, preview)
			return result, err
		}
		if target != nil {
			write, err := run.patchLive(ctx, output.Table, *target, targetVersion)
			if err != nil {
				return result, err
			}
			result.Live, result.Rows = &write, write.Rows
			break
		}
		files, rows, err := run.export(ctx, inputs, stage, output)
		if err != nil {
			return result, fmt.Errorf("output from %q: %w", output.Table, err)
		}
		result.Files += files
		result.Rows += rows
	}
	result.SourceReads = reader.Stats.SourceReads
	result.OfficeCLICalls = run.office.Calls
	result.Storage = store.mode()
	result.SnapshotBytes = snapshotBytes
	result.ScratchPeakBytes = scratch.Peak()
	result.SQLiteLimitBytes = store.heapLimit(storage.Mode == "disk")
	if store.disk {
		info, err := os.Stat(filepath.Join(scratch.Dir(), workspaceFileName))
		if err != nil {
			return result, err
		}
		result.DiskBytes = info.Size()
	}
	return result, nil
}

func (run *engine) loadSources(ctx context.Context, root string, sources []Source) error {
	root, err := filepath.Abs(root)
	if err != nil {
		return err
	}
	if resolved, err := filepath.EvalSymlinks(root); err == nil {
		root = resolved
	}
	var projections []data.Projection
	parts := make([][]relation, len(sources))
	for i, source := range sources {
		if err := run.available(source.Name); err != nil {
			return err
		}
		run.named[source.Name] = relation{}
		parts[i], err = run.planSource(ctx, root, source, &projections)
		if err != nil {
			return fmt.Errorf("source %q: %w", source.Name, err)
		}
	}
	if err := run.reader.ProjectAll(ctx, projections); err != nil {
		return err
	}
	for i, source := range sources {
		table := parts[i][0]
		if len(parts[i]) > 1 {
			var err error
			table, err = run.appendTables(ctx, parts[i])
			if err != nil {
				return fmt.Errorf("source %q: %w", source.Name, err)
			}
		}
		run.named[source.Name] = table
	}
	return nil
}

func (run *engine) planSource(ctx context.Context, root string, source Source, projections *[]data.Projection) ([]relation, error) {
	if len(source.Columns) == 0 {
		return nil, fmt.Errorf("a source requires at least one input column")
	}
	columns := source.Provenance.schema(source.Columns)
	if err := checkColumns(columns); err != nil {
		return nil, err
	}
	if len(source.Files) == 0 {
		return nil, fmt.Errorf("no files were configured")
	}
	var parts []relation
	for _, input := range source.Files {
		headers, err := headerMap(source.Columns, input.Columns)
		if err != nil {
			return nil, err
		}
		if input.Workbook != "" {
			part, err := run.loadLive(ctx, input, columns, headers, source.Provenance)
			if err != nil {
				return nil, err
			}
			parts = append(parts, part)
			continue
		}
		paths, err := inputPaths(ctx, root, input)
		if err != nil {
			return nil, err
		}
		for _, path := range paths {
			selection := data.Selection{Path: path, Sheet: input.Sheet, Table: input.Table}
			part, err := run.planFile(ctx, root, selection, columns, headers, source.Provenance, projections)
			if err != nil {
				return nil, err
			}
			parts = append(parts, part)
		}
	}
	return parts, nil
}

func inputPaths(ctx context.Context, root string, input Input) ([]string, error) {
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
	path, err := filescope.Source(ctx, path)
	if err != nil {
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

func (run *engine) planFile(ctx context.Context, root string, selection data.Selection, columns []Column, headers []string, provenance Provenance, projections *[]data.Projection) (relation, error) {
	var err error
	selection.Path, err = filescope.Source(ctx, selection.Path)
	if err != nil {
		return relation{}, err
	}
	selection.Path, err = data.CanonicalPath(selection.Path)
	if err != nil {
		return relation{}, err
	}
	key, err := json.Marshal(struct {
		Selection  data.Selection
		Columns    []Column
		Headers    []string
		Provenance Provenance `json:",omitzero"`
	}{selection, columns, headers, provenance})
	if err != nil {
		return relation{}, err
	}
	if table, ok := run.loaded[string(key)]; ok {
		return table, nil
	}
	table, err := run.newTable(ctx, columns)
	if err != nil {
		return relation{}, err
	}
	origin := rowOrigin{fields: provenance}
	if provenance.File != "" {
		origin.file = provenancePath(root, selection.Path)
	}
	*projections = append(*projections, data.Projection{Selection: selection, Columns: headers, Visit: run.insertRows(ctx, table, origin)})
	run.loaded[string(key)] = table
	return table, nil
}

func (run *engine) loadProjection(ctx context.Context, key string, columns []Column, origin rowOrigin, read func(func(int, []string, data.Format) error) error) (relation, error) {
	if table, ok := run.loaded[key]; ok {
		return table, nil
	}
	table, err := run.newTable(ctx, columns)
	if err != nil {
		return relation{}, err
	}
	if err := read(run.insertRows(ctx, table, origin)); err != nil {
		return relation{}, err
	}
	run.loaded[key] = table
	return table, nil
}

func (run *engine) insertRows(ctx context.Context, table relation, origin rowOrigin) func(int, []string, data.Format) error {
	insert := table.insert() + " VALUES (" + placeholders(len(table.columns)) + ")"
	values := make([]any, len(table.columns))
	return func(number int, row []string, format data.Format) error {
		for i, raw := range row {
			value, err := table.columns[i].parse(raw, format)
			if err != nil {
				return err
			}
			values[i] = value
		}
		if len(row) < len(values) {
			origin.values(values[len(row):], number, format)
		}
		return run.store.exec(ctx, insert, values...)
	}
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
