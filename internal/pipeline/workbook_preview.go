package pipeline

import (
	"context"
	"fmt"
	"path/filepath"
	"slices"

	"officeroutines/internal/data"
)

const previewChangeLimit = 25
const previewOriginColumns = 3

type WorkbookPreview struct {
	InputRows    int                `json:"input_rows"`
	MatchedRows  int                `json:"matched_rows"`
	ChangedCells int                `json:"changed_cells"`
	Changes      []WorkbookCellDiff `json:"changes"`
	Unmatched    []PreviewRow       `json:"unmatched"`
	PreviousRows *int               `json:"previous_rows,omitempty"`
	ResultRows   *int               `json:"result_rows,omitempty"`
	FieldCells   int                `json:"field_cells,omitempty"`
}

type PreviewRow struct {
	File  string `json:"file"`
	Sheet string `json:"sheet,omitempty"`
	Row   int    `json:"row"`
}

type WorkbookCellDiff struct {
	Source PreviewRow `json:"source"`
	Sheet  string     `json:"sheet"`
	Cell   string     `json:"cell"`
	Before string     `json:"before"`
	After  string     `json:"after"`
}

func previewInputRow(root string, values []any) ([]any, PreviewRow) {
	index := len(values) - previewOriginColumns
	file := filepath.FromSlash(values[index].(string))
	if !filepath.IsAbs(file) {
		file = filepath.Join(root, file)
	}
	sheet, _ := values[index+1].(string)
	return values[:index], PreviewRow{File: file, Sheet: sheet, Row: int(values[index+2].(int64))}
}

func (preview *WorkbookPreview) addChange(source PreviewRow, sheet, cell, before, after string) {
	preview.ChangedCells++
	if len(preview.Changes) < previewChangeLimit {
		preview.Changes = append(preview.Changes, WorkbookCellDiff{source, sheet, cell, before, after})
	}
}

// PreviewWorkbookUpdate plans a keyed update without staging a workbook or
// calling OfficeCLI. The preview identifies rows in their original inputs.
func PreviewWorkbookUpdate(ctx context.Context, reader *data.Reader, spec Spec, inputs string) (WorkbookPreview, error) {
	preview := WorkbookPreview{Changes: []WorkbookCellDiff{}, Unmatched: []PreviewRow{}}
	if len(spec.Sources) != 1 || len(spec.Steps) != 0 || spec.HasLiveOutput() || len(spec.Outputs) != 1 || spec.Outputs[0].Update == nil ||
		len(spec.Outputs[0].Update.ImageColumns) != 0 || spec.Outputs[0].Table != spec.Sources[0].Name {
		return preview, fmt.Errorf("report preview requires one mapped source and one saved table update")
	}
	for _, input := range spec.Sources[0].Files {
		if input.Workbook != "" {
			return preview, fmt.Errorf("report preview requires saved inputs")
		}
	}
	spec.Sources = slices.Clone(spec.Sources)
	spec.Sources[0].Provenance = Provenance{File: "_preview_source_file", Sheet: "_preview_source_sheet", Row: "_preview_source_row"}
	_, err := execute(ctx, reader, spec, inputs, "", &preview)
	return preview, err
}
