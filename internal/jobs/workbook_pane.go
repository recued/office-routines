package jobs

import (
	"context"
	"encoding/json"
	"fmt"
	"io"
	"os"
	"path/filepath"

	"officeroutines/internal/data"
)

type paneWorkbookRequest struct {
	Action string              `json:"action"`
	Path   string              `json:"path,omitempty"`
	Inputs string              `json:"inputs,omitempty"`
	Source ReportWorkbookInput `json:"source,omitempty"`
	Draft  json.RawMessage     `json:"draft,omitempty"`
	Live   *[2][]AmountCell    `json:"live,omitempty"`
	Digest string              `json:"digest,omitempty"`
}

// RunWorkbookPane provides the same workbook job operations used by the
// saved-file CLI. The companion supplies the path of the connected pane.
func RunWorkbookPane(ctx context.Context, workbook string, payload json.RawMessage) (any, error) {
	var request paneWorkbookRequest
	if err := decodeSpec(payload, &request); err != nil {
		return nil, err
	}
	for _, path := range []string{request.Path, request.Inputs} {
		if path != "" && !filepath.IsAbs(path) {
			return nil, fmt.Errorf("choose a full local file or folder path")
		}
	}
	switch request.Action {
	case "open-job":
		return openPaneJob(request.Path)
	case "amount-sheets":
		return InspectAmountWorkbook(request.Path)
	case "amount-preview", "amount-save", "amount-copy", "amount-export":
		var spec AmountJob
		if err := decodeSpec(request.Draft, &spec); err != nil {
			return nil, err
		}
		for _, source := range []AmountSource{spec.Left, spec.Right} {
			if source.Path != "" && !filepath.IsAbs(source.Path) {
				return nil, fmt.Errorf("choose a full local file path for the saved workbook")
			}
		}
		if request.Action == "amount-preview" {
			return compareAmounts(ctx, spec, "", request.Live)
		}
		if request.Action == "amount-export" {
			review, err := compareAmounts(ctx, spec, "", request.Live)
			if err != nil {
				return nil, err
			}
			if review.Digest != request.Digest {
				return nil, fmt.Errorf("the amounts changed; preview the comparison again")
			}
			return nil, exportAmountReview(ctx, spec, review, workbook, request.Path)
		}
		for _, source := range []*AmountSource{&spec.Left, &spec.Right} {
			if source.Path == "" {
				source.Path = workbook
			}
			if !filepath.IsAbs(source.Path) {
				return nil, fmt.Errorf("save the current workbook to a local XLSX file first")
			}
		}
		if request.Action == "amount-copy" {
			return runAmountJob(ctx, spec, "", request.Path, request.Digest)
		}
		if _, _, err := amountSources(spec, ""); err != nil {
			return nil, err
		}
		return nil, savePaneJob(ctx, request.Path, spec)
	case "report-inspect", "report-preview", "report-copy", "report-save":
		if !filepath.IsAbs(workbook) {
			return nil, fmt.Errorf("save the current workbook to a local XLSX file first")
		}
		if request.Action == "report-inspect" {
			selection := request.Source
			if info, err := os.Stat(request.Inputs); err == nil && info.IsDir() {
				selection = ReportWorkbookInput{}
			}
			return InspectTableReport(ctx, request.Inputs, workbook, selection)
		}
		var spec tableReportSpec
		if err := decodeSpec(request.Draft, &spec); err != nil {
			return nil, err
		}
		spec.Base = workbook
		if spec.Inputs != "" && !filepath.IsAbs(spec.Inputs) || spec.FieldSource != nil && !filepath.IsAbs(spec.FieldSource.File) {
			return nil, fmt.Errorf("choose a local source file or folder")
		}
		draft, err := json.Marshal(spec)
		if err != nil {
			return nil, err
		}
		switch request.Action {
		case "report-preview":
			return previewTableReport(ctx, draft, Options{})
		case "report-save":
			if _, err := planTableReport(ctx, draft, Options{}); err != nil {
				return nil, err
			}
			return nil, savePaneJob(ctx, request.Path, spec)
		case "report-copy":
			reader := &data.Reader{}
			result, err := runTableReport(ctx, reader, draft, Options{}, request.Path)
			if err != nil {
				return nil, err
			}
			return Receipt{Output: request.Path, Rows: result.Rows, Reads: reader.Stats, Pipeline: &result}, nil
		}
	}
	return nil, fmt.Errorf("unknown workbook job action")
}

func readPaneJob(path string) ([]byte, error) {
	if err := requireExtension(path, ".json"); err != nil {
		return nil, err
	}
	info, err := os.Stat(path)
	if err != nil {
		return nil, err
	}
	if !info.Mode().IsRegular() || info.Size() > 256<<10 {
		return nil, fmt.Errorf("choose a saved OfficeRoutines job JSON file")
	}
	file, err := os.Open(path)
	if err != nil {
		return nil, err
	}
	defer file.Close()
	return io.ReadAll(io.LimitReader(file, 256<<10))
}

func openPaneJob(path string) (any, error) {
	payload, err := readPaneJob(path)
	if err != nil {
		return nil, err
	}
	var header struct{ Kind string }
	if err := json.Unmarshal(payload, &header); err != nil {
		return nil, err
	}
	directory := filepath.Dir(path)
	switch header.Kind {
	case amountJobKind:
		var spec AmountJob
		if err := decodeSpec(payload, &spec); err != nil {
			return nil, err
		}
		sources, _, err := amountSources(spec, directory)
		spec.Left, spec.Right = sources[0], sources[1]
		return spec, err
	case tableReportKind:
		var spec tableReportSpec
		if err := decodeSpec(payload, &spec); err != nil {
			return nil, err
		}
		if spec.Version != 1 {
			return nil, fmt.Errorf("choose a report job saved by this version of OfficeRoutines")
		}
		spec.Base = relativeTo(directory, spec.Base)
		if spec.Inputs != "" {
			spec.Inputs = relativeTo(directory, spec.Inputs)
		}
		if spec.FieldSource != nil {
			spec.FieldSource.File = relativeTo(directory, spec.FieldSource.File)
		}
		return spec, nil
	default:
		return nil, fmt.Errorf("choose a saved report or amount comparison")
	}
}

func savePaneJob(ctx context.Context, path string, spec any) error {
	if err := requireExtension(path, ".json"); err != nil {
		return err
	}
	payload, err := json.MarshalIndent(spec, "", "  ")
	if err != nil {
		return err
	}
	return publishStaged(ctx, path, "job.json", func(stage string) error {
		return os.WriteFile(filepath.Join(stage, "job.json"), append(payload, '\n'), 0o600)
	})
}
