package jobs

import (
	"context"
	"fmt"
	"os"
	"path/filepath"
	"strings"

	"officeroutines/internal/data"
	"officeroutines/internal/ooxml"
)

const documentTemplateKind = "fill_office_template"
const chartRefreshKind = "refresh_powerpoint_chart"
const repeatSlideKind = "repeat_powerpoint_slide"

type documentSource struct {
	File  string `json:"file"`
	Sheet string `json:"sheet,omitempty"`
	Table string `json:"table,omitempty"`
}

func (source documentSource) selection(directory string) (data.Selection, error) {
	file := relativeTo(directory, source.File)
	extension := strings.ToLower(filepath.Ext(file))
	if source.File == "" || extension != ".csv" && extension != ".xlsx" ||
		source.Sheet != "" && source.Table != "" ||
		extension == ".csv" && (source.Sheet != "" || source.Table != "") ||
		extension == ".xlsx" && source.Sheet == "" && source.Table == "" {
		return data.Selection{}, fmt.Errorf("choose a CSV file or a worksheet or table in a saved XLSX workbook")
	}
	return data.Selection{Path: file, Sheet: source.Sheet, Table: source.Table}, nil
}

type documentTemplate struct {
	Version    int               `json:"version"`
	Kind       string            `json:"kind"`
	App        ooxml.App         `json:"app"`
	Template   string            `json:"template"`
	Source     documentSource    `json:"source"`
	NameColumn string            `json:"name_column"`
	Fields     []documentMapping `json:"fields"`
	Output     string            `json:"output,omitempty"`
}

type documentMapping struct {
	Target string `json:"target"`
	Source string `json:"source"`
}

type documentPreview struct {
	Rows   int                `json:"rows"`
	Slides int                `json:"slides,omitempty"`
	File   string             `json:"file,omitempty"`
	Sample []ooxml.TextChange `json:"sample"`
}

func documentProjection(fields []documentMapping, firstColumn string) ([]string, []int, error) {
	var headers []string
	index := make(map[string]int)
	if firstColumn != "" {
		headers = append(headers, firstColumn)
		index[firstColumn] = 0
	}
	columns := make([]int, len(fields))
	for i, field := range fields {
		if strings.TrimSpace(field.Source) == "" {
			return nil, nil, fmt.Errorf("each text target needs a source column")
		}
		if _, ok := index[field.Source]; !ok {
			index[field.Source] = len(headers)
			headers = append(headers, field.Source)
		}
		columns[i] = index[field.Source]
	}
	return headers, columns, nil
}

func documentEdits(fields []documentMapping, indexes []int, values []string) []ooxml.TextEdit {
	edits := make([]ooxml.TextEdit, len(fields))
	for i, field := range fields {
		edits[i] = ooxml.TextEdit{Target: field.Target, Value: values[indexes[i]]}
	}
	return edits
}

func runDocumentTemplate(ctx context.Context, reader *data.Reader, spec documentTemplate, directory, output string) (result documentPreview, err error) {
	if spec.Version != 1 || spec.Kind != documentTemplateKind || spec.App != ooxml.WordApp && spec.App != ooxml.SlidesApp ||
		spec.Template == "" || strings.TrimSpace(spec.NameColumn) == "" || len(spec.Fields) == 0 || len(spec.Fields) > ooxml.MaxTextTargets {
		return result, fmt.Errorf("choose a Word or PowerPoint template, an output name column, and named text mappings")
	}
	selection, err := spec.Source.selection(directory)
	if err != nil {
		return result, err
	}
	headers, indexes, err := documentProjection(spec.Fields, spec.NameColumn)
	if err != nil {
		return result, err
	}
	sourcePath := relativeTo(directory, spec.Template)
	if err := requireExtension(sourcePath, spec.App.Extension()); err != nil {
		return result, err
	}
	build := func(templatePath, stage string) error {
		template, err := ooxml.OpenNamedText(ctx, templatePath, spec.App)
		if err != nil {
			return err
		}
		defer template.Close()
		names := make(map[string]bool)
		err = reader.ProjectSelection(ctx, selection, headers, func(row int, columns []string, format data.Format) error {
			row += format.RowOffset
			name := strings.TrimSpace(columns[0])
			if name == "" {
				return fmt.Errorf("source row %d needs an output name", row)
			}
			file := portableOfficeFilename(name, "document", spec.App.Extension())
			if key := strings.ToLower(file); names[key] {
				return fmt.Errorf("source row %d repeats output name %q", row, name)
			} else {
				names[key] = true
			}
			edits := documentEdits(spec.Fields, indexes, columns)
			changes, err := template.Preview(edits)
			if err != nil {
				return fmt.Errorf("source row %d: %w", row, err)
			}
			if stage != "" {
				target := filepath.Join(stage, file)
				if err := template.Write(ctx, target, edits); err != nil {
					return err
				}
				if err := ooxml.VerifyNamedText(ctx, target, spec.App, edits); err != nil {
					return err
				}
			}
			if result.Rows == 0 {
				result.File, result.Sample = file, changes
			}
			result.Rows++
			return nil
		})
		if err == nil && result.Rows == 0 {
			return fmt.Errorf("the selected source has no data rows")
		}
		return err
	}
	if output == "" {
		err = build(sourcePath, "")
	} else {
		err = writeBundle(ctx, output, func(stage string) error {
			input, err := os.MkdirTemp(stage, ".template-")
			if err != nil {
				return err
			}
			snapshot := filepath.Join(input, "template"+spec.App.Extension())
			if err := data.CopySaved(ctx, sourcePath, snapshot); err != nil {
				return err
			}
			if err := build(snapshot, stage); err != nil {
				return err
			}
			return os.RemoveAll(input)
		})
	}
	return result, err
}
