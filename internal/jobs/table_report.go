package jobs

import (
	"context"
	"errors"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"slices"
	"strings"

	"officeroutines/internal/data"
	"officeroutines/internal/filescope"
	"officeroutines/internal/ooxml"
	"officeroutines/internal/pipeline"
)

const (
	tableReportKind = "table_report"
	tableReportFile = "report.xlsx"
)

type tableReportSpec struct {
	Version       int                      `json:"version"`
	Kind          string                   `json:"kind"`
	Mode          string                   `json:"mode"`
	Base          string                   `json:"base"`
	Inputs        string                   `json:"inputs"`
	WorkbookInput *ReportWorkbookInput     `json:"workbook_input,omitempty"`
	Output        string                   `json:"output,omitempty"`
	Table         string                   `json:"table"`
	Key           reportMapping            `json:"key"`
	Values        []reportMapping          `json:"values"`
	Fields        []pipeline.WorkbookField `json:"fields,omitempty"`
	FieldValues   map[string]string        `json:"field_values,omitempty"`
	FieldSource   *reportFieldSource       `json:"field_source,omitempty"`
}

type reportFieldSource struct {
	documentSource
	Row int `json:"row,omitempty"`
}

type reportMapping struct {
	Source string `json:"source"`
	Target string `json:"target"`
	Type   string `json:"type"`
	Scale  int    `json:"scale,omitempty"`
}

type TableReportInputs struct {
	Headers       []string                   `json:"headers"`
	Tables        []ooxml.ExcelTableHeadings `json:"tables"`
	SourceChoices []reportWorkbookChoice     `json:"source_choices,omitempty"`
	SourceIssue   string                     `json:"source_issue,omitempty"`
}

type ReportWorkbookInput struct {
	Sheet string `json:"sheet,omitempty"`
	Table string `json:"table,omitempty"`
}

type reportWorkbookChoice struct {
	Title     string              `json:"title"`
	Selection ReportWorkbookInput `json:"selection"`
}

// InspectTableReport lists the report tables and discovers the selected
// source headers. Preview and execution validate the mapped records.
func InspectTableReport(ctx context.Context, inputs, workbook string, selection ReportWorkbookInput) (TableReportInputs, error) {
	result := TableReportInputs{Headers: []string{}}
	info, err := os.Stat(inputs)
	if err != nil {
		return result, err
	}
	if info.IsDir() {
		if selection != (ReportWorkbookInput{}) {
			return result, fmt.Errorf("a sheet or table selection requires an XLSX source file")
		}
		result.Headers, err = csvReportHeaders(ctx, inputs)
	} else {
		err = inspectWorkbookInput(ctx, inputs, selection, &result)
	}
	if err != nil {
		return result, err
	}
	err = withReportWorkbook(ctx, workbook, func(book *ooxml.Workbook) error {
		var err error
		result.Tables, err = book.TableHeadings()
		return err
	})
	return result, err
}

func csvReportHeaders(ctx context.Context, inputDirectory string) ([]string, error) {
	files, err := reportCSVFiles(ctx, inputDirectory)
	if err != nil {
		return nil, err
	}
	var common []string
	for i, file := range files {
		headers, err := firstReportRow(ctx, file.Path, "")
		if err != nil {
			return nil, err
		}
		if len(headers) == 0 {
			return nil, fmt.Errorf("%s needs a CSV header row", file.Path)
		}
		unique := uniqueReportHeaders(headers)
		if i == 0 {
			common = unique
		} else {
			available := make(map[string]bool, len(unique))
			for _, name := range unique {
				available[name] = true
			}
			common = slices.DeleteFunc(common, func(name string) bool { return !available[name] })
		}
	}
	if len(common) == 0 {
		return nil, fmt.Errorf("the CSV files need shared, unique column headers")
	}
	return common, nil
}

func firstReportRow(ctx context.Context, file, sheet string) ([]string, error) {
	var headers []string
	err := data.Rows(ctx, file, sheet, func(_ int, row []string) error {
		headers = row
		return io.EOF
	})
	if errors.Is(err, io.EOF) {
		err = nil
	}
	return headers, err
}

func uniqueReportHeaders(headers []string) []string {
	if len(headers) > 0 {
		headers[0] = strings.TrimPrefix(headers[0], "\ufeff")
	}
	counts := make(map[string]int, len(headers))
	for _, name := range headers {
		counts[name]++
	}
	return slices.DeleteFunc(headers, func(name string) bool {
		return strings.TrimSpace(name) == "" || counts[name] != 1
	})
}

func inspectWorkbookInput(ctx context.Context, file string, selection ReportWorkbookInput, result *TableReportInputs) error {
	if selection.Sheet != "" && selection.Table != "" {
		return fmt.Errorf("choose one source worksheet or named table")
	}
	return withReportWorkbook(ctx, file, func(book *ooxml.Workbook) error {
		tables, err := book.TableHeadings()
		if err != nil {
			return err
		}
		for _, table := range tables {
			result.SourceChoices = append(result.SourceChoices, reportWorkbookChoice{
				Title: table.Name + " · " + table.Sheet, Selection: ReportWorkbookInput{Table: table.Name},
			})
		}
		for _, sheet := range book.SheetNames() {
			result.SourceChoices = append(result.SourceChoices, reportWorkbookChoice{
				Title: sheet + " · worksheet", Selection: ReportWorkbookInput{Sheet: sheet},
			})
		}
		if len(result.SourceChoices) == 0 {
			return fmt.Errorf("choose a source workbook with a worksheet")
		}
		if selection == (ReportWorkbookInput{}) {
			return nil
		}
		var sheet string
		window := ooxml.ExcelTableBounds{FirstRow: 1}
		switch {
		case selection.Table != "":
			table, err := book.Table("", selection.Table)
			if err != nil {
				result.SourceIssue = err.Error()
				return nil
			}
			window, err = table.Bounds()
			if err != nil {
				result.SourceIssue = err.Error()
				return nil
			}
			sheet = table.Sheet
		case selection.Sheet != "":
			sheet, err = book.Sheet(selection.Sheet)
			if err != nil {
				result.SourceIssue = err.Error()
				return nil
			}
		}
		err = book.Rows(ctx, sheet, nil, func(number int, row []string) error {
			if number < window.FirstRow {
				return nil
			}
			if window.FirstColumn > 0 {
				row = row[min(window.FirstColumn-1, len(row)):min(window.LastColumn, len(row))]
			}
			if headers := uniqueReportHeaders(row); len(headers) > 0 {
				result.Headers = headers
			}
			return io.EOF
		})
		if err != nil && !errors.Is(err, io.EOF) {
			return err
		}
		if len(result.Headers) == 0 {
			result.SourceIssue = "The selected source needs unique, nonempty column headers."
		}
		return nil
	})
}

func withReportWorkbook(ctx context.Context, workbook string, read func(*ooxml.Workbook) error) (err error) {
	if err := requireExtension(workbook, ".xlsx"); err != nil {
		return err
	}
	workbook, err = filescope.Source(ctx, workbook)
	if err != nil {
		return err
	}
	info, err := os.Stat(workbook)
	if err != nil {
		return err
	}
	if !info.Mode().IsRegular() {
		return fmt.Errorf("%s must be a saved XLSX workbook", workbook)
	}
	source, err := os.Open(workbook)
	if err != nil {
		return err
	}
	defer source.Close()
	info, err = source.Stat()
	if err != nil {
		return err
	}
	book, err := ooxml.OpenWorkbook(source, info.Size())
	if err != nil {
		return err
	}
	defer func() { err = errors.Join(err, book.Close()) }()
	return read(book)
}

func reportCSVFiles(ctx context.Context, directory string) ([]pipeline.Input, error) {
	directory, err := filepath.Abs(directory)
	if err != nil {
		return nil, err
	}
	directory, err = filescope.Source(ctx, directory)
	if err != nil {
		return nil, err
	}
	entries, err := os.ReadDir(directory)
	if err != nil {
		return nil, err
	}
	var files []pipeline.Input
	for _, entry := range entries {
		if !entry.IsDir() && !strings.HasPrefix(entry.Name(), ".") && strings.EqualFold(filepath.Ext(entry.Name()), ".csv") {
			files = append(files, pipeline.Input{Path: filepath.Join(directory, entry.Name())})
		}
	}
	if len(files) == 0 {
		return nil, fmt.Errorf("%s contains no CSV exports", directory)
	}
	return files, nil
}

type plannedTableReport struct {
	base, inputs string
	pipeline     *pipeline.Spec
	fields       *pipeline.WorkbookFields
	fieldInput   os.FileInfo
}

func (plan plannedTableReport) checkFieldInput() error {
	if plan.fieldInput == nil {
		return nil
	}
	current, err := os.Stat(plan.fields.Source.Path)
	if err != nil {
		return err
	}
	if !os.SameFile(plan.fieldInput, current) || plan.fieldInput.Size() != current.Size() ||
		!plan.fieldInput.ModTime().Equal(current.ModTime()) {
		return fmt.Errorf("the field source changed while filling the table and fields")
	}
	return nil
}

func planTableReport(ctx context.Context, payload []byte, options Options) (plan plannedTableReport, err error) {
	var spec tableReportSpec
	if err := decodeSpec(payload, &spec); err != nil {
		return plan, err
	}
	fill := spec.Mode == "fill"
	if spec.Version != 1 || spec.Kind != tableReportKind || (!fill && spec.Mode != "refresh" && spec.Mode != "template") {
		return plan, fmt.Errorf("choose a version 1 report job in existing-report, template, or fill mode")
	}
	hasFields := len(spec.Fields) > 0
	hasTable := spec.Table != "" || len(spec.Values) > 0
	if strings.TrimSpace(spec.Base) == "" || !hasTable && !hasFields ||
		hasTable && (strings.TrimSpace(spec.Table) == "" || len(spec.Values) == 0) {
		return plan, fmt.Errorf("choose a base workbook and map a named table or template fields")
	}
	if hasFields && !fill || !hasFields && (spec.FieldSource != nil || spec.FieldValues != nil) {
		return plan, fmt.Errorf("field values require template field mappings in fill mode")
	}
	jobDirectory := filepath.Dir(options.JobPath)
	plan.base = relativeTo(jobDirectory, spec.Base)
	if options.ReportPath != "" {
		if spec.Mode != "refresh" {
			return plan, fmt.Errorf("only existing-report jobs accept a replacement report")
		}
		plan.base = options.ReportPath
	}
	if err := requireExtension(plan.base, ".xlsx"); err != nil {
		return plan, err
	}
	plan.base, err = filepath.Abs(plan.base)
	if err != nil {
		return plan, err
	}
	if hasFields {
		plan.fields = &pipeline.WorkbookFields{Mappings: spec.Fields, Values: spec.FieldValues}
		if spec.FieldSource != nil {
			if spec.FieldValues != nil || spec.FieldSource.Row < 0 {
				return plan, fmt.Errorf("choose entered field values or a source record with a valid row")
			}
			source := spec.FieldSource.documentSource
			if !hasTable && options.InputDirectory != "" {
				source.File, err = filepath.Abs(options.InputDirectory)
				if err != nil {
					return plan, err
				}
			}
			selection, err := source.selection(jobDirectory)
			if err != nil {
				return plan, err
			}
			selection.Path, err = filepath.Abs(selection.Path)
			if err != nil {
				return plan, err
			}
			plan.fields.Source, plan.fields.Row = selection, spec.FieldSource.Row
			if hasTable {
				// A workbook may supply both the header record and the table.
				// Check the header file across both reads before publishing.
				resolved, err := filescope.Source(ctx, selection.Path)
				if err != nil {
					return plan, err
				}
				plan.fields.Source.Path, err = data.CanonicalPath(resolved)
				if err != nil {
					return plan, err
				}
				plan.fieldInput, err = os.Stat(plan.fields.Source.Path)
				if err != nil {
					return plan, err
				}
			}
		} else if !hasTable && options.InputDirectory != "" {
			return plan, fmt.Errorf("a replacement source requires a field source file in the job")
		}
	}
	if !hasTable {
		return plan, nil
	}
	input := options.InputDirectory
	if input == "" {
		if strings.TrimSpace(spec.Inputs) == "" {
			return plan, fmt.Errorf("choose a CSV folder or XLSX source workbook")
		}
		input = relativeTo(jobDirectory, spec.Inputs)
	}
	directory, files, err := reportInputs(ctx, input, spec.WorkbookInput)
	if err != nil {
		return plan, err
	}
	mappings := spec.Values
	var keys []string
	if !fill {
		mappings = append([]reportMapping{spec.Key}, mappings...)
		keys = []string{"column_0"}
	}
	columns := make([]pipeline.Column, len(mappings))
	sourceHeaders := make(map[string]string, len(mappings))
	targetHeaders := make(map[string]string, len(mappings))
	for i, mapping := range mappings {
		if strings.TrimSpace(mapping.Source) == "" || strings.TrimSpace(mapping.Target) == "" {
			return plan, fmt.Errorf("each report mapping needs a source and target header")
		}
		name := fmt.Sprintf("column_%d", i)
		columns[i] = pipeline.Column{Name: name, Type: mapping.Type, Scale: mapping.Scale, Nullable: fill || i > 0}
		sourceHeaders[name], targetHeaders[name] = mapping.Source, mapping.Target
	}
	for i := range files {
		files[i].Columns = sourceHeaders
	}
	plan.inputs = directory
	plan.pipeline = &pipeline.Spec{
		Version: 1, Kind: "pipeline",
		Sources: []pipeline.Source{{Name: "data", Columns: columns, Files: files}},
		Outputs: []pipeline.Output{{Table: "data", File: tableReportFile, Update: &pipeline.WorkbookTarget{
			Path: plan.base, Table: spec.Table, Keys: keys, Columns: targetHeaders, Fill: fill, Fields: plan.fields,
		}}},
	}
	return plan, nil
}

func reportInputs(ctx context.Context, path string, workbook *ReportWorkbookInput) (root string, files []pipeline.Input, err error) {
	path, err = filepath.Abs(path)
	if err != nil {
		return "", nil, err
	}
	if workbook == nil {
		files, err = reportCSVFiles(ctx, path)
		return path, files, err
	}
	if (workbook.Sheet == "") == (workbook.Table == "") {
		return "", nil, fmt.Errorf("a report workbook input needs one source worksheet or named table")
	}
	if err := requireExtension(path, ".xlsx"); err != nil {
		return "", nil, err
	}
	return filepath.Dir(path), []pipeline.Input{{Path: path, Sheet: workbook.Sheet, Table: workbook.Table}}, nil
}

func PreviewTableReport(ctx context.Context, options Options) (pipeline.WorkbookPreview, error) {
	payload, err := readJob(ctx, options.JobPath)
	if err != nil {
		return pipeline.WorkbookPreview{}, err
	}
	return previewTableReport(ctx, payload, options)
}

func previewTableReport(ctx context.Context, payload []byte, options Options) (pipeline.WorkbookPreview, error) {
	plan, err := planTableReport(ctx, payload, options)
	if err != nil {
		return pipeline.WorkbookPreview{}, err
	}
	reader := &data.Reader{}
	if plan.pipeline != nil {
		preview, err := pipeline.PreviewWorkbookUpdate(ctx, reader, *plan.pipeline, plan.inputs)
		if err != nil {
			return preview, err
		}
		return preview, plan.checkFieldInput()
	}
	preview := pipeline.WorkbookPreview{Changes: []pipeline.WorkbookCellDiff{}, Unmatched: []pipeline.PreviewRow{}}
	_, err = pipeline.FillWorkbookFields(ctx, reader, plan.base, "", *plan.fields, &preview)
	return preview, err
}

func runTableReport(ctx context.Context, reader *data.Reader, payload []byte, options Options, output string) (result pipeline.Result, err error) {
	if err := requireExtension(output, ".xlsx"); err != nil {
		return result, err
	}
	plan, err := planTableReport(ctx, payload, options)
	if err != nil {
		return result, err
	}
	err = publishStaged(ctx, output, tableReportFile, func(stage string) error {
		if plan.pipeline != nil {
			result, err = pipeline.Run(ctx, reader, *plan.pipeline, plan.inputs, stage)
		} else {
			result, err = pipeline.FillWorkbookFields(ctx, reader, plan.base, filepath.Join(stage, tableReportFile), *plan.fields, nil)
		}
		if err != nil {
			return err
		}
		return plan.checkFieldInput()
	})
	return result, err
}
